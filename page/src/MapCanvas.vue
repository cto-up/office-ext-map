<script setup lang="ts">
import {
  type AppImage,
  type AppOp,
  type AppPresence,
  type OfficeApp,
} from "office-ext-sdk";
import {
  computed,
  nextTick,
  onBeforeUnmount,
  onMounted,
  reactive,
  ref,
  shallowRef,
  useTemplateRef,
  watch,
} from "vue";
import type { OfficeCursors } from "office-ext-sdk/parts";
import type { OfficeText } from "office-ext-sdk/parts/text";
import { tickText, type TextFormat } from "office-ext-sdk/text";
import { asOpened, closeUp } from "./closeUp";
import { movePoint } from "./figures";
import DialogBox from "./DialogBox.vue";
import DropDown, { type Choice } from "./DropDown.vue";
import Formats from "./Formats.vue";
import Icon from "./Icon.vue";
import ImageTool from "./ImageTool.vue";
import ThingLook from "./ThingLook.vue";
import type { Words } from "./i18n";
import {
  around,
  behind,
  beyond,
  between,
  boxOf,
  chars,
  clamp,
  facing,
  fit,
  foldedBox,
  freeSpot,
  GROUP,
  groupsOf,
  hiddenIn,
  holds,
  inReadingOrder,
  isShown,
  LIMIT,
  middle,
  newId,
  NOTE,
  NOTE_EDGE,
  noteFor,
  headOf,
  insideOf,
  pathOf,
  PILE,
  picturesOf,
  sideOf,
  SIDES,
  snap,
  toMap,
  unionOf,
  upFrom,
  withImage,
  wayOf,
  withInside,
  withPictures,
  zoomAt,
  type ArrowEl,
  type Box,
  type GroupEl,
  type Look,
  type MapEl,
  type NoteEl,
  type Side,
  type SubmapEl,
  type Thing,
  type View,
} from "./model";
import OpenThing, { type Way } from "./OpenThing.vue";
import { PASSAGE } from "./PassageBar.vue";
import {
  dive,
  ease,
  openSize,
  roomFor,
  stageZoom,
  travel,
  viewInto,
  viewOn,
  type Opening,
} from "./stage";
import NoteSlide from "./NoteSlide.vue";
import { nextOf, startOf, stepFrom, type Show } from "./story";
import type { Spot, Step, Telling } from "./trail";
import ThingBox from "./ThingBox.vue";
import type { Facts } from "./useFacts";
import { IMAGE_TYPES, type Images } from "./useImages";
import { groundStyle, type Theme } from "./themes";
import { put, type Maps } from "./useMaps";
import ArrangeImage from "./ArrangeImage.vue";
import { PICTURES_LIMIT } from "./figures";
import ImagesDialog from "./ImagesDialog.vue";
import LayoutPicker from "./LayoutPicker.vue";
import { format, formatKeys } from "./writing";

const props = defineProps<{
  app: OfficeApp;
  map: MapEl;
  /** Of what is opened or presented. */
  theme: Theme;
  maps: Maps;
  facts: Facts;
  images: Images;
  /** The thing the address names. */
  at: string;
  /** Where the person was on this map, when they come back out of another. */
  came: Step | null;
  others: AppPresence[];
  /** What is presented: nothing can be changed meanwhile. */
  show: Show | null;
  /** It was gone into from a story on another map, which waits. */
  nested: boolean;
  w: Words;
  /** What may be added at the end of an arrow, beside a note. */
  adds: Choice[];
}>();
const emit = defineEmits<{
  select: [id: string];
  open: [thing: Thing];
  /** Into another map, once the view is there. */
  enter: [thing: SubmapEl, spot: Spot, at: Telling, story: string];
  /** While presenting: which of its stories is said before going in. */
  into: [thing: SubmapEl];
  /** Back to the story that waits, to go on after this map or not. */
  out: [goOn: boolean];
  own: [group: GroupEl];
  arrived: [];
  page: [id: string];
  link: [url: string];
  links: [page: string];
  takeOff: [ids: string[]];
  /** A new thing at the end of an arrow from this one. */
  grow: [what: string, from: string, side: Side, end?: Point, words?: string];
  /** A page, to be written beside the map. */
  write: [page: string];
  added: [title: string];
  say: [sentence: string, undo?: () => void];
  /** Where what is presented is; `of` is 0 when nobody can say. */
  step: [
    at: { n: number; of: number; name: string; whole: boolean; into: boolean },
  ];
  end: [];
  keep: [steps: string[]];
}>();
type Point = { x: number; y: number };

const canEdit = computed(() => props.app.canEdit && !props.show);
const here = computed(() => props.maps.of(props.map.id));
const things = computed(() => here.value.things);
const byId = computed(() => new Map(things.value.map((t) => [t.id, t])));
/** Groups lie under all the rest, the largest at the bottom. */
const ordered = computed(() => {
  const groups = things.value
    .filter((t) => t.type === "group")
    .sort((a, b) => b.w * b.h - a.w * a.h);
  return [
    ...groups,
    ...inReadingOrder(things.value.filter((t) => t.type !== "group")),
  ];
});
const drawn = computed(() =>
  ordered.value.filter((t) => !hidden.value.has(t.id)),
);

// ---- Folded groups: one box each, with what is in it out of sight

const calm = matchMedia("(prefers-reduced-motion: reduce)");
/** Draws each step of a move, from 0 to 1; `next` is 0 after the last. */
function animate(
  ms: number,
  draw: (t: number) => void,
  next: (frame: number) => void,
) {
  const began = performance.now();
  const step = (now: number) => {
    const t = ms && !calm.matches ? clamp((now - began) / ms, 0, 1) : 1;
    draw(t);
    next(t < 1 ? requestAnimationFrame(step) : 0);
  };
  step(began);
}

const inside = computed(() => groupsOf(things.value));
/** The groups this person has folded, or that started so. */
const folds = shallowRef<ReadonlySet<string>>(new Set());
/** How far each is folded: from 0, left out, to 1. */
const tuck = shallowRef<ReadonlyMap<string, number>>(new Map());
let folding = 0;
function foldTo(next: ReadonlySet<string>, ms = 480) {
  folds.value = next;
  const was = tuck.value;
  const goals = [...new Set([...was.keys(), ...next])].map((id) => ({
    id,
    from: was.get(id) ?? 0,
    to: next.has(id) ? 1 : 0,
  }));
  if (goals.every((g) => g.from === g.to)) return;
  cancelAnimationFrame(folding);
  animate(
    ms,
    (t) =>
      (tuck.value = new Map(
        goals.flatMap(({ id, from, to }): [string, number][] => {
          const p = from + (to - from) * ease(t);
          return p ? [[id, p]] : [];
        }),
      )),
    (frame) => (folding = frame),
  );
}
onBeforeUnmount(() => cancelAnimationFrame(folding));
/** Unfolds what these are hidden in, and these. */
function unfold(...ids: string[]) {
  const all = new Set(ids.flatMap((id) => [id, ...upFrom(inside.value, id)]));
  const left = [...folds.value].filter((id) => !all.has(id));
  if (left.length < folds.value.size) foldTo(new Set(left));
}
const closed = computed(() =>
  [...folds.value].filter((id) => tuck.value.get(id) === 1).join("\n"),
);
const hidden = computed(() =>
  hiddenIn(inside.value, new Set(closed.value.split("\n").filter(Boolean))),
);
const seenAs = (id: string) => hidden.value.get(id) ?? id;
const counts = computed(() => {
  const by = new Map<string, number>();
  for (const t of things.value)
    if (t.type !== "group")
      for (const g of upFrom(inside.value, t.id))
        by.set(g, (by.get(g) ?? 0) + 1);
  return by;
});
/** The groups that are folded when the map is opened. */
const startFolds = (now: Thing[]) =>
  now.filter((t) => t.type === "group" && t.folded).map((t) => t.id);
let begun = false;
watch(
  things,
  (now, before) => {
    if (!now.length) return;
    if (!begun) {
      begun = true;
      const spot = props.came?.spot;
      if (spot) return foldTo(spot.folds, 0);
      const sought = upFrom(inside.value, props.at);
      return foldTo(
        new Set(startFolds(now).filter((id) => !sought.includes(id))),
        0,
      );
    }
    if (!folds.value.size) return;
    // What was just put in the place of a folded group is not lost in it.
    const was = hiddenIn(groupsOf(before ?? []), folds.value);
    const lost = [...hiddenIn(inside.value, folds.value).keys()];
    unfold(
      ...lost
        .filter((id) => !was.has(id))
        .flatMap((id) => upFrom(inside.value, id)),
    );
  },
  { immediate: true },
);
// ---- The space that folded groups leave closes up, on this screen only

const STILL = { dx: 0, dy: 0 };
type Shift = typeof STILL;
/** What is in a folded group, as soon as it starts to fold. */
const gone = computed(() => hiddenIn(inside.value, folds.value));
const seen = computed(() => things.value.filter((t) => !gone.value.has(t.id)));
const close = computed(() => closeUp(seen.value, folds.value));
/** How far from its saved place each thing is seen. */
const offs = computed(() => {
  const by = new Map<string, Shift>();
  if (!folds.value.size) return by;
  for (const t of things.value) {
    const m = middle(boxOf(byId.value.get(gone.value.get(t.id) ?? t.id)!));
    const at = close.value.to(m);
    by.set(t.id, { dx: at.x - m.x, dy: at.y - m.y });
  }
  return by;
});
/** On the way there, from where things were seen. */
const slide = shallowRef<{ from: Map<string, Shift>; p: number } | null>(null);
function offOf(id: string): Shift {
  const to = offs.value.get(id) ?? STILL;
  const from = slide.value?.from.get(id);
  if (!from) return to;
  const { p } = slide.value!;
  return {
    dx: from.dx + (to.dx - from.dx) * p,
    dy: from.dy + (to.dy - from.dy) * p,
  };
}
/** What stays where it is on the screen while the rest moves around it. */
let pinned = "";
let anchor = "";
let sliding = 0;
/** Where things were last seen. */
let lastLaid: ReadonlyMap<string, Box> = new Map();
watch(close, (_, before) => {
  const from = new Map<string, Shift>();
  let moves = false;
  for (const t of things.value) {
    const was = lastLaid.get(t.id);
    const b = boxOf(t);
    const m = middle(b);
    const at = before.to(m);
    const { dx, dy } = shifts.value.get(t.id) ?? STILL;
    from.set(
      t.id,
      was
        ? { dx: was.x - b.x - dx, dy: was.y - b.y - dy }
        : { dx: at.x - m.x, dy: at.y - m.y },
    );
    const to = offs.value.get(t.id) ?? STILL;
    const now = from.get(t.id)!;
    moves ||= Math.hypot(now.dx - to.dx, now.dy - to.dy) > 0.5;
  }
  const added = things.value.find((t) => !lastLaid.has(t.id))?.id;
  // Office's answer comes while things still move: the same one stays.
  const pin = pinned || added || (sliding ? anchor : "");
  pinned = "";
  if (!moves || !lastLaid.size) return;
  anchor = pin;
  cancelAnimationFrame(sliding);
  const steady = !!pin && !(playing && riding);
  let was = from.get(pin);
  animate(
    480,
    (t) => {
      slide.value = t < 1 ? { from, p: ease(t) } : null;
      const now = offOf(pin);
      if (steady && was) {
        const { zoom, tx, ty } = view.value;
        view.value = {
          zoom,
          tx: tx - (now.dx - was.dx) * zoom,
          ty: ty - (now.dy - was.dy) * zoom,
        };
      }
      was = now;
    },
    (frame) => (sliding = frame),
  );
});
onBeforeUnmount(() => cancelAnimationFrame(sliding));
/** Where a thing is seen once nothing moves, with nothing open. */
function restAt(t: Thing): Box {
  const b = folds.value.has(t.id) ? foldedBox(boxOf(t)) : boxOf(t);
  const { dx, dy } = offs.value.get(t.id) ?? STILL;
  return { ...b, x: b.x + dx, y: b.y + dy };
}
/** A move on the screen, as it is saved. */
function savedMove({ lead, dx, dy }: Move): Shift {
  const t = byId.value.get(lead);
  if (!t || !folds.value.size) return { dx, dy };
  const [m, at] = [middle(boxOf(t)), middle(restAt(t))];
  const to = close.value.from({ x: at.x + dx, y: at.y + dy });
  return { dx: to.x - m.x, dy: to.y - m.y };
}

// ---- What is seen

const root = useTemplateRef<HTMLElement>("root");
const size = reactive({ w: 800, h: 600 });
const view = ref<View>({ tx: 0, ty: 0, zoom: 1 });
let looked = false;
function measure() {
  const r = root.value!.getBoundingClientRect();
  if (!r.width) return;
  const same = size.w === r.width && size.h === r.height;
  size.w = r.width;
  size.h = r.height;
  // Made larger to present, what is open stays in the middle.
  const to = same || steered ? null : aim();
  if (to && playing) play(openId.value, to);
  else if (to) view.value = to;
  if (!looked && things.value.length) first();
}
function first() {
  looked = true;
  const { came } = props;
  emit("arrived");
  const from = byId.value.get(came?.at ?? "");
  if (came && from?.type === "submap" && !shut(from))
    return comeOut(from, came);
  const at = byId.value.get(props.at);
  if (at) lookAt(at);
  else fitAll();
}
const watcher = new ResizeObserver(measure);
onMounted(() => {
  watcher.observe(root.value!);
  measure();
});
onBeforeUnmount(() => watcher.disconnect());
watch(things, () => !looked && things.value.length && first());

const wholeView = () => fit(unionOf(seen.value.map(restAt)), size.w, size.h);
function fitAll() {
  view.value = wholeView();
}
function lookAt(t: Thing) {
  view.value = viewOn(restAt(t), Math.max(view.value.zoom, 0.6), size);
}
/** Moves the view only when the thing is out of it. */
function show(t: Thing) {
  if (playing || openId.value) return;
  const b = restAt(t);
  const { tx, ty, zoom } = view.value;
  const [x, y] = [b.x * zoom + tx, b.y * zoom + ty];
  const out =
    x < 0 || y < 60 || x + b.w * zoom > size.w || y + b.h * zoom > size.h - 60;
  if (out) lookAt(t);
}
const zoomBy = (by: number) => (
  steer(),
  (view.value = zoomAt(
    view.value,
    size.w / 2,
    size.h / 2,
    view.value.zoom * by,
  ))
);
const zoomTo = (z: number) => (
  steer(),
  (view.value = zoomAt(view.value, size.w / 2, size.h / 2, z))
);

// ---- The stage: a thing open in the middle, and the way to the next

const openId = ref("");
/** What is opening, open or closing: two at most, on the way between them. */
const acts = shallowRef<Opening[]>([]);
/** The group the view is on. */
const framed = ref("");
/** Where the view was before anything was open. */
let home: { view: View; folds: ReadonlySet<string> } | null = null;
/** The person moved the view: it is not moved back. */
let steered = false;
/** The view goes with what plays. */
let riding = false;
/** The open thing fills the screen, so the tools would lie on it. They are
 * back once the person moves the view. */
const filled = ref(false);
let playing = 0;
/** The things of the story so far, in order, and the arrows followed. */
const path = shallowRef<string[]>([]);
const told = shallowRef(new Set<string>());
let ended = true;
const sheet = useTemplateRef<InstanceType<typeof OpenThing>[]>("sheet");

function steer() {
  going.value = false;
  riding = false;
  steered = true;
  filled.value = false;
  framed.value = "";
}
const viewFor = (t: Thing) =>
  t.type === "group" || t.type === "submap"
    ? fit(restAt(t), size.w, size.h, t.type === "group" ? 1.6 : 3)
    : viewOn(restAt(t), stageZoom(size), size);
/** The view of what the story is on. */
function aim(): View | null {
  const t = byId.value.get(openId.value || framed.value);
  return t ? viewFor(t) : props.show && begun ? wholeView() : null;
}
function opening(t: Thing, p: number): Opening {
  const box = restAt(t);
  const { w, h } = t.type === "group" ? box : openSize(size);
  return { id: t.id, p, box, w, h };
}
/** Opens this one, closes the one before, and goes there, all in one move;
 * `then` is not run when the person moves the view meanwhile. */
function play(id: string, to: View | null, way = travel, then?: () => void) {
  cancelAnimationFrame(playing);
  const trip = to && way(view.value, to, size);
  const start = new Map(acts.value.map((a) => [a.id, a.p]));
  if (id && !start.has(id)) start.set(id, 0);
  openId.value = id;
  riding = !!trip;
  filled.value = !!id && riding;
  const draw = (t: number) => {
    if (trip && riding) view.value = trip.at(t);
    if (start.size)
      acts.value = [...start].flatMap(([one, was]) => {
        const el = byId.value.get(one);
        if (!el || (t === 1 && one !== id)) return [];
        const [goal, e] =
          one === id
            ? [1, ease(clamp((t - 0.12) / 0.88, 0, 1))]
            : [0, ease(clamp(t / 0.85, 0, 1))];
        return [opening(el, was + (goal - was) * e)];
      });
  };
  animate(trip?.ms ?? 480, draw, (frame) => {
    playing = frame;
    if (!frame && riding) then?.();
  });
}
onBeforeUnmount(() => {
  cancelAnimationFrame(playing);
  void props.facts.readText("");
});

watch(openId, (id) => {
  const t = byId.value.get(id);
  void props.facts.readText(t?.type === "page" ? t.ref : "");
});
/** A link in a page: to where it is on the map, or else in Office. */
function follow(id: string) {
  const t = here.value.things.find((x) => x.type === "page" && x.ref === id);
  if (t && !shut(t)) expand(t);
  else emit("page", id);
}

const shut = (t: Thing) => props.facts.shut(t);

/** The view in which the picture on a card is the map it shows. */
const into = (t: SubmapEl) =>
  viewInto(
    restAt(t),
    asOpened(props.maps.of(t.ref).things).map((s) => s.box),
    size,
  );
/** The place and the zoom one has, whatever the size of the screen then. */
function whereNow(): Spot {
  const v = (openId.value && !steered && home?.view) || view.value;
  return {
    ...toMap(v, size.w / 2, size.h / 2),
    zoom: v.zoom,
    folds: folds.value,
  };
}
/** On the way into another map, the tools are out of the way. */
const going = ref(false);
function enter(t: SubmapEl, story?: string) {
  if (shut(t)) return;
  if (props.show && story === undefined) return emit("into", t);
  if (editing.value) finish();
  settle();
  rest();
  choose([t.id]);
  const from = whereNow();
  going.value = true;
  play("", into(t), dive, () =>
    emit(
      "enter",
      t,
      from,
      {
        step: step.value,
        path: path.value,
        told: told.value,
        folds: ownFolds,
      },
      story ?? "",
    ),
  );
}
function comeOut(t: SubmapEl, { spot, show }: Step) {
  view.value = into(t);
  if (show) {
    waiting = false;
    ended = false;
    step.value = show.at.step;
    path.value = show.at.path;
    told.value = new Set(show.at.told);
    ownFolds = show.at.folds;
    choose([t.id]);
    play("", viewFor(t), dive, () => show.goOn && forward());
    framed.value = t.id;
    return;
  }
  const to = spot
    ? viewOn({ x: spot.x, y: spot.y, w: 0, h: 0 }, spot.zoom, size)
    : wholeView();
  play("", to, dive);
  focusOn(t.id);
}
/** Opens a thing in the middle; a group is shown whole. `back` is a step
 * back on the way: it is not told twice. */
function expand(t: Thing, { back = false } = {}) {
  if (shut(t)) return;
  if (editing.value) finish();
  settle();
  rest();
  const was = openId.value || framed.value;
  if (!was) {
    home = { view: view.value, folds: folds.value };
    steered = false;
    if (ended) {
      path.value = [];
      told.value = new Set();
    }
    ended = false;
  }
  if (!back && was !== t.id) {
    // Into a group, the way is that of an arrow from before it.
    const into = upFrom(inside.value, t.id).includes(was);
    const ways = here.value.arrows.filter((a) => {
      const [f, to] = [seenAs(a.from), seenAs(a.to)];
      return (
        (f === was && to === t.id) ||
        (to === was && f === t.id) ||
        (into && a.to === t.id && told.value.has(a.from))
      );
    });
    path.value = [...path.value, t.id];
    told.value = new Set([...told.value, t.id, ...ways.map((a) => a.id)]);
  }
  unfold(t.id);
  choose([t.id]);
  if (t.type === "group" || t.type === "submap") {
    play("", viewFor(t));
    framed.value = t.id;
    return focusOn(t.id);
  }
  framed.value = "";
  play(t.id, viewFor(t));
  void nextTick(() => opened()?.focus());
}
function fold(t: GroupEl) {
  if (editing.value) finish();
  settle();
  rest();
  const open = openId.value || framed.value;
  const back = open === t.id || upFrom(inside.value, open).includes(t.id);
  pinned = t.id;
  foldTo(new Set([...folds.value, t.id]));
  if (back) collapse();
}
/** Folds a group, or unfolds it and shows it whole. */
function toggle(t: GroupEl) {
  if (folds.value.has(t.id)) return expand(t);
  fold(t);
  choose([t.id]);
  focusOn(t.id);
}
const act = (t: Thing) =>
  t.type === "group" ? toggle(t) : t.type === "submap" ? enter(t) : expand(t);
const opened = () => sheet.value?.find((s) => s.id() === openId.value);
/** Where the view was. With other groups folded since, that place is
 * elsewhere: the thing one comes from is in the middle. */
function homeFrom(id: string): View | null {
  if (!home) return null;
  const same =
    home.folds.size === folds.value.size &&
    [...home.folds].every((g) => folds.value.has(g));
  const t = byId.value.get(gone.value.get(id) ?? id);
  return same || !t ? home.view : viewOn(restAt(t), home.view.zoom, size);
}
/** Back to its place, and the view to where it was. */
function collapse() {
  const id = openId.value || framed.value;
  if (!id) return;
  framed.value = "";
  play("", steered ? null : homeFrom(id));
  focusOn(id);
}
/** The whole map, with the way of the story on it. */
function pullBack() {
  framed.value = "";
  steered = false;
  ended = true;
  play("", wholeView());
}
const endOf = (arrow: ArrowEl, end: "from" | "to"): Way[] => {
  const t = byId.value.get(seenAs(arrow[end]));
  if (!t) return [];
  return [
    {
      arrow: arrow.id,
      to: t.id,
      label: arrow.label,
      name: props.facts.nameOf(t),
      locked: shut(t),
    },
  ];
};
function waysOf(id: string) {
  const place = new Map(ordered.value.map((t, i) => [t.id, i]));
  // Several to what a folded group holds are one, to it.
  const sorted = (ways: Way[]) =>
    [...new Map(ways.map((way) => [way.to, way])).values()].sort(
      (a, b) => place.get(a.to)! - place.get(b.to)!,
    );
  const { arrows } = here.value;
  return {
    before: sorted(
      arrows.filter((a) => a.to === id).flatMap((a) => endOf(a, "from")),
    ),
    after: sorted(
      arrows.filter((a) => a.from === id).flatMap((a) => endOf(a, "to")),
    ),
  };
}
/** Whether there was a next one. */
function onward(): boolean {
  const next = nextOf(shownNow() || (props.show && path.value.at(-1)) || "", {
    order: ordered.value.filter((t) => !shut(t)).map((t) => t.id),
    inside: inside.value,
    arrows: here.value.arrows,
    told: told.value,
    seenAs,
  });
  if (next) expand(byId.value.get(next)!);
  return !!next;
}
/** The way one came. */
function backward() {
  const been = path.value.filter((id) => byId.value.has(id));
  if (been.length < 2) return void (props.nested && emit("out", false));
  path.value = been.slice(0, -1);
  expand(byId.value.get(been.at(-2)!)!, { back: true });
}
const shownNow = () => openId.value || framed.value;

// ---- Presenting: a kept story, or along the arrows

/** Of a kept story, which of its steps. */
const step = ref(-1);
const can = (id: string) => {
  const t = byId.value.get(id);
  return !!t && !shut(t);
};
const current = computed(() =>
  props.show?.steps ? props.show.steps[step.value] : path.value.at(-1),
);
/** The person's own folds, for when it ends. */
let ownFolds: ReadonlySet<string> = new Set();
/** Nothing open, and no story yet. */
function clear() {
  if (editing.value) finish();
  settle();
  rest();
  cancelAnimationFrame(playing);
  playing = 0;
  acts.value = [];
  openId.value = "";
  filled.value = false;
  choose([]);
  forgetWay();
}
/** Not so when one comes back to a story: comeOut goes on with it. */
let waiting = true;
async function present() {
  await nextTick();
  if (!props.show || !waiting) return;
  clear();
  step.value = -1;
  ownFolds = folds.value;
  foldTo(new Set(startFolds(things.value)), 0);
  measure();
  if (props.show.steps) return forward();
  const { from = "" } = props.show;
  const order = ordered.value.map((t) => t.id).filter(can);
  const id = can(from) ? from : startOf(order, here.value.arrows);
  if (id) expand(byId.value.get(id)!);
}
async function finished(was: Show) {
  waiting = true;
  await nextTick();
  if (was.steps) forgetWay();
  choose([]);
  foldTo(ownFolds, 0);
  measure();
  pullBack();
}
watch(
  () => props.show,
  (now, was) => (now ? present() : was && finished(was)),
);
onMounted(() => props.show && present());
function forward() {
  const steps = props.show!.steps;
  if (!steps) return void (onward() || theEnd());
  const next = stepFrom(steps, step.value, 1, can);
  if (next < 0) return theEnd();
  step.value = next;
  expand(byId.value.get(steps[next]!)!);
}
function theEnd() {
  if (props.nested) emit("out", true);
  else if (shownNow()) showWhole();
}
/** First to where the story is, when the person looked elsewhere. */
function back() {
  const at = current.value;
  if (at && shownNow() !== at && can(at))
    return expand(byId.value.get(at)!, { back: true });
  const steps = props.show!.steps;
  if (!steps) return backward();
  const last = stepFrom(steps, step.value, -1, can);
  if (last < 0) return void (props.nested && emit("out", false));
  step.value = last;
  expand(byId.value.get(steps[last]!)!, { back: true });
}
/** The map that the story is on, if one may go into it. */
const door = computed(() => {
  const t = byId.value.get(framed.value);
  return props.show && t?.type === "submap" && !shut(t) ? t : undefined;
});
const goIn = () => door.value && enter(door.value);
/** The whole map, and the story goes on from where it is. */
function showWhole() {
  choose([]);
  steered = false;
  play("", wholeView());
}
function overview() {
  const at = current.value;
  if (shownNow()) showWhole();
  else if (at && can(at)) expand(byId.value.get(at)!, { back: true });
}
watch(
  () => {
    const steps = props.show?.steps;
    const t = byId.value.get(current.value ?? "");
    return {
      n: steps
        ? steps.slice(0, step.value + 1).filter(can).length
        : path.value.length,
      of: steps?.filter(can).length ?? 0,
      name: t ? props.facts.nameOf(t) : "",
      whole: !shownNow(),
      into: !!door.value,
    };
  },
  (at) => props.show && emit("step", at),
);
function presentKey(e: KeyboardEvent) {
  if (e.metaKey || e.ctrlKey || e.altKey) return;
  const k = e.key.toLowerCase();
  if (k === "enter" && (e.target as Element).closest("button, a")) return;
  if (k === "escape") emit("end");
  else if (k === "arrowright") forward();
  else if (k === "arrowleft") back();
  else if (k === "enter" && door.value) goIn();
  else if (k === "backspace" && props.nested) emit("out", false);
  else if (k === "pagedown") readOr(true, forward);
  else if (k === "pageup") readOr(false, back);
  // The black-screen button of a presenter's remote sends one of the last two.
  else if (["o", "b", "."].includes(k)) overview();
  else return;
  e.preventDefault();
}
watch(
  () => !!props.show,
  (on) => {
    if (on) window.addEventListener("keydown", presentKey);
    else window.removeEventListener("keydown", presentKey);
  },
  { immediate: true },
);
onBeforeUnmount(() => window.removeEventListener("keydown", presentKey));

/** What an arrow joins to the open thing, which stays bright. */
const joined = computed(() => {
  if (!openId.value) return null;
  const all = new Set([openId.value]);
  for (const a of here.value.arrows) {
    if (a.from === openId.value) all.add(seenAs(a.to));
    if (a.to === openId.value) all.add(seenAs(a.from));
  }
  return all;
});
watch(things, () => {
  if (openId.value && !byId.value.has(openId.value)) play("", null);
});
watch([things, size, offs], () => {
  if (!playing && acts.value.length)
    acts.value = acts.value.flatMap((a) => {
      const t = byId.value.get(a.id);
      return t ? [opening(t, a.p)] : [];
    });
});

/** The part of the map on the screen, and a little around it. */
const sight = computed((): Box => {
  const { tx, ty, zoom } = view.value;
  const room = 300;
  return {
    x: (-tx - room) / zoom,
    y: (-ty - room) / zoom,
    w: (size.w + 2 * room) / zoom,
    h: (size.h + 2 * room) / zoom,
  };
});
const meets = (a: Box, b: Box) =>
  a.x < b.x + b.w && b.x < a.x + a.w && a.y < b.y + b.h && b.y < a.y + a.h;
/** Only what is on the screen is drawn, and what is held. */
const visible = computed(() => {
  const box = sight.value;
  if (things.value.length <= 100) return drawn.value;
  return drawn.value.filter((t) => {
    return selected.value.has(t.id) || meets(restAt(t), box);
  });
});

const heldBy = (t: SubmapEl) =>
  shut(t)
    ? null
    : { things: props.maps.of(t.ref).things, said: props.maps.holds(t.ref) };
const urlOf = props.images.urlOf;
const firstUrl = (t: Thing) =>
  t.type === "note" && t.image ? urlOf(t.image) : undefined;
/** The images of the notes on the screen, which alone are read. */
const wanted = computed(() =>
  drawn.value
    .flatMap((t) =>
      t.type === "note" && meets(restAt(t), sight.value)
        ? picturesOf(t).map((p) => p.image)
        : [],
    )
    .join(),
);
watch(wanted, (ids) => ids && props.images.want(ids.split(",")), {
  immediate: true,
});

// ---- Selection

const selected = shallowRef(new Set<string>());
const arrowPicked = ref("");
const choose = (ids: Iterable<string>, tell = true) => {
  selected.value = new Set(ids);
  arrowPicked.value = "";
  framed.value = "";
  if (tell)
    emit("select", selected.value.size === 1 ? [...selected.value][0]! : "");
};
watch(
  () => props.at,
  (id) => {
    if (id === "" || selected.value.has(id)) return;
    const t = byId.value.get(id);
    if (!t) return;
    choose([id], false);
    if (begun) unfold(...upFrom(inside.value, id));
    if (looked) show(t);
  },
  { immediate: true },
);
watch(things, () => {
  const left = [...selected.value].filter((id) => byId.value.has(id));
  if (left.length < selected.value.size) selected.value = new Set(left);
  if (!selected.value.size && byId.value.has(props.at))
    choose([props.at], false);
});
const one = computed(() =>
  selected.value.size === 1
    ? byId.value.get([...selected.value][0]!)
    : undefined,
);

// ---- Tools

type Tool = "select" | "note" | "group" | "arrow";
const tool = ref<Tool>("select");
const from = ref("");
/** Where the pointer is on the map while an arrow is drawn. */
const loose = ref<{ x: number; y: number } | null>(null);
const over = ref("");
/** The arrow whose end is held, and which end; `from` is then the other. */
const turned = ref<{ id: string; end: "from" | "to" } | null>(null);
/** A line is pulled from a dot, or an arrow by its end. */
const pulling = ref(false);
const giveUp = (e: KeyboardEvent) => {
  if (e.key !== "Escape") return;
  e.preventDefault();
  e.stopPropagation();
  held = null;
  rest();
};
watch(pulling, (on) => {
  if (on) window.addEventListener("keydown", giveUp, true);
  else window.removeEventListener("keydown", giveUp, true);
});
onBeforeUnmount(() => window.removeEventListener("keydown", giveUp, true));
function pickTool(t: Tool) {
  tool.value = t;
  from.value = t === "arrow" && one.value ? one.value.id : "";
  loose.value = null;
}
function rest() {
  tool.value = "select";
  from.value = "";
  loose.value = null;
  over.value = "";
  turned.value = null;
  pulling.value = false;
}

/** Writing starts at once: Office answers behind. */
function begin(el: NoteEl | GroupEl, more: AppOp[] = []) {
  void props.maps.change([put(el), ...more]);
  if (!byId.value.has(el.id)) return;
  choose([el.id]);
  void edit(el.id);
}
function addNote(at: { x: number; y: number }) {
  rest();
  const el: NoteEl = {
    id: newId("note"),
    type: "note",
    map: props.map.id,
    x: Math.round(at.x - NOTE.w / 2),
    y: Math.round(at.y - NOTE.h / 2),
    ...NOTE,
    text: "",
    color: "yellow",
  };
  begin(el);
}
function addGroup(at?: { x: number; y: number }) {
  rest();
  const inside = [...selected.value].flatMap((id) => byId.value.get(id) ?? []);
  const box: Box =
    at || !inside.length
      ? {
          x: Math.round((at ?? centre()).x - GROUP.w / 2),
          y: Math.round((at ?? centre()).y - GROUP.h / 2),
          ...GROUP,
        }
      : around(inside);
  const el: GroupEl = {
    id: newId("group"),
    type: "group",
    map: props.map.id,
    ...box,
    title: "",
  };
  begin(el);
}
const centre = () =>
  close.value.from(toMap(view.value, size.w / 2, size.h / 2));
/** By keyboard, a tool acts at once, where there is room. */
function useTool(t: Tool, byKey: boolean) {
  if (t === "group" && (byKey || selected.value.size)) return void addGroup();
  if (t === "note" && byKey) {
    const at = freeSpot(things.value, NOTE, centre());
    return void addNote({ x: at.x + NOTE.w / 2, y: at.y + NOTE.h / 2 });
  }
  pickTool(t);
}

const arrowTo = (a: string, b: string): ArrowEl => ({
  id: newId("arrow"),
  type: "arrow",
  map: props.map.id,
  from: a,
  to: b,
  label: "",
});
/** Its words are there to write; only by keyboard is one taken to them. */
async function join(a: string, b: string, byKey = false) {
  rest();
  if (a === b || !byId.value.has(a) || !byId.value.has(b)) return;
  const twin = twinOf(a, b);
  if (twin) return pickArrow(twin.id);
  const el = arrowTo(a, b);
  void props.maps.change([put(el)]);
  if (here.value.arrows.some((x) => x.id === el.id)) {
    pickArrow(el.id);
    if (byKey) await toWords();
  }
}
async function toWords() {
  await nextTick();
  root.value?.querySelector<HTMLInputElement>(".bar input")?.focus();
}
const twinOf = (a: string, b: string) =>
  here.value.arrows.find((x) => x.from === a && x.to === b);
function turn(id: string, end: "from" | "to", to: string) {
  const a = here.value.arrows.find((x) => x.id === id);
  rest();
  if (!a || a[end] === to) return;
  const next = { from: a.from, to: a.to, [end]: to };
  if (next.from === next.to) return;
  const twin = twinOf(next.from, next.to);
  if (twin) return pickArrow(twin.id);
  void patch(id, { [end]: to });
}
function reverse(a: ArrowEl) {
  near.value = null;
  void patch(a.id, { from: a.to, to: a.from });
}
function pickArrow(id: string) {
  selected.value = new Set();
  arrowPicked.value = id;
  emit("select", "");
}

// ---- Moving

interface Move {
  /** The one that is held; the others follow it. */
  lead: string;
  ids: Set<string>;
  dx: number;
  dy: number;
}
const move = shallowRef<Move | null>(null);
const stretch = shallowRef<{ id: string; dw: number; dh: number } | null>(null);
const frame = shallowRef<Box | null>(null);
type Held =
  | { is: "pan"; view: View }
  | {
      is: "thing";
      id: string;
      ids: Set<string>;
      from: Box;
      others: Box[];
      moving: boolean;
    }
  | { is: "grip"; id: string }
  | { is: "frame"; x: number; y: number }
  | { is: "arrow"; id: string }
  | { is: "link"; id: string; side: Side }
  | { is: "end" }
  | { is: "words" }
  | { is: "tool" };
let held: (Held & { px: number; py: number; moved: boolean }) | null = null;
const fingers = new Map<number, { x: number; y: number }>();
let pinch: { far: number; view: View; x: number; y: number } | null = null;

const spot = (e: { clientX: number; clientY: number }) => {
  const r = root.value!.getBoundingClientRect();
  return { x: e.clientX - r.left, y: e.clientY - r.top };
};
const thingAt = (e: Event) =>
  (e.target as Element).closest<HTMLElement>("[data-id]")?.dataset.id ?? "";
const underPoint = (p: { x: number; y: number }) =>
  [...drawn.value].reverse().find((t) => holds(nowAt(t), p))?.id ?? "";
/** What an arrow would reach there. The group that the other end is in is one
 * only by its name: the rest of it is empty space. */
function reached(p: Point) {
  const inside = groupsOf(things.value);
  const mine = new Set<string>();
  for (let g = inside.get(from.value); g; g = inside.get(g)) mine.add(g);
  return (
    [...drawn.value]
      .reverse()
      .find((t) => holds(mine.has(t.id) ? { ...nowAt(t), h: 48 } : nowAt(t), p))
      ?.id ?? ""
  );
}

/** The press that ended was a move: it selects no link it was on. */
let dragged = false;
function clicked(e: MouseEvent) {
  if (!dragged || !(e.target as Element).closest(".thing a")) return;
  e.preventDefault();
  e.stopPropagation();
}

function down(e: PointerEvent) {
  settle();
  dragged = false;
  const el = e.target as Element;
  if (el.closest("button, input, textarea, office-text, .sheet")) return;
  near.value = null;
  if (editing.value) finish();
  const p = spot(e);
  fingers.set(e.pointerId, p);
  // A link gets its click, unless the press moves.
  if (!el.closest("a")) root.value!.setPointerCapture(e.pointerId);
  if (fingers.size === 2) {
    const [a, b] = [...fingers.values()] as [typeof p, typeof p];
    held = null;
    move.value = null;
    if (pulling.value) rest();
    pinch = {
      far: Math.hypot(a.x - b.x, a.y - b.y),
      view: view.value,
      x: (a.x + b.x) / 2,
      y: (a.y + b.y) / 2,
    };
    return;
  }
  if (e.button === 1) return hold({ is: "pan", view: view.value }, p);
  if (e.button !== 0) return;
  const at = toMap(view.value, p.x, p.y);
  const dot = el.closest<HTMLElement>("[data-dot]")?.dataset;
  if (dot && dots.value) {
    const { id } = dots.value;
    rest();
    from.value = id;
    pulling.value = true;
    return hold({ is: "link", id, side: dot.dot as Side }, p);
  }
  const end = el.closest<HTMLElement>("[data-end]")?.dataset.end as
    "from" | "to" | undefined;
  if (end && pickedArrow.value) {
    const { a } = pickedArrow.value;
    rest();
    from.value = end === "from" ? a.to : a.from;
    turned.value = { id: a.id, end };
    pulling.value = true;
    return hold({ is: "end" }, p);
  }
  const id = thingAt(e);
  if (tool.value === "note" || tool.value === "group")
    return hold({ is: "tool" }, p);
  if (tool.value === "arrow") {
    if (!id) return rest();
    if (from.value && from.value !== id) return void join(from.value, id);
    from.value = id;
    loose.value = at;
    return hold({ is: "arrow", id }, p);
  }
  const arrow = el.closest<HTMLElement>("[data-arrow]")?.dataset.arrow;
  if (arrow) {
    pickArrow(arrow);
    // On the way up: the press itself takes the focus away.
    if (twice(arrow) && canEdit.value) hold({ is: "words" }, p);
    return;
  }
  if (!id) {
    if (e.shiftKey) return hold({ is: "frame", ...at }, p);
    return hold({ is: "pan", view: view.value }, p);
  }
  if (canEdit.value && el.closest("[data-grip]"))
    return hold({ is: "grip", id }, p);
  if (e.shiftKey) {
    const next = new Set(selected.value);
    if (!next.delete(id)) next.add(id);
    return choose(next);
  }
  const was = selected.value.has(id);
  // A finger moves the view, and only what it has selected; so does a press
  // inside a group.
  const area =
    byId.value.get(id)?.type === "group" && !el.closest("[data-head]");
  const moves = canEdit.value && (was || (e.pointerType !== "touch" && !area));
  if (!was) pending = id;
  on = id;
  if (!moves) return hold({ is: "pan", view: view.value }, p);
  const ids = withInside(was ? selected.value : [id], things.value);
  hold(
    {
      is: "thing",
      id,
      ids,
      from: restAt(byId.value.get(id)!),
      others: drawn.value.filter((t) => !ids.has(t.id)).map(restAt),
      moving: false,
    },
    p,
  );
}
/** What a press selects when it turns out to be no pan. */
let pending = "";
/** What it was on. */
let on = "";
function hold(what: Held, { x, y }: { x: number; y: number }) {
  held = { ...what, px: x, py: y, moved: false };
}

function moved(e: PointerEvent) {
  const p = spot(e);
  const at = toMap(view.value, p.x, p.y);
  if (fingers.has(e.pointerId)) fingers.set(e.pointerId, p);
  if (pinch && fingers.size === 2) {
    const [a, b] = [...fingers.values()] as [typeof p, typeof p];
    const far = Math.hypot(a.x - b.x, a.y - b.y);
    const v = zoomAt(
      pinch.view,
      pinch.x,
      pinch.y,
      (pinch.view.zoom * far) / pinch.far,
    );
    steer();
    view.value = {
      ...v,
      tx: v.tx + (a.x + b.x) / 2 - pinch.x,
      ty: v.ty + (a.y + b.y) / 2 - pinch.y,
    };
    return;
  }
  if (from.value) {
    loose.value = at;
    over.value = reached(at);
  }
  if (!held) hover(e, p);
  if (held) {
    const [sx, sy] = [p.x - held.px, p.y - held.py];
    if (!held.moved && Math.hypot(sx, sy) < 4) return;
    if (!held.moved) root.value!.setPointerCapture(e.pointerId);
    held.moved = true;
    const { zoom } = view.value;
    const [dx, dy] = [sx / zoom, sy / zoom];
    if (held.is === "pan") {
      steer();
      view.value = {
        ...held.view,
        tx: held.view.tx + sx,
        ty: held.view.ty + sy,
      };
    } else if (held.is === "thing") {
      if (!selected.value.has(held.id)) choose([held.id], false);
      const near = snap(
        { ...held.from, x: held.from.x + dx, y: held.from.y + dy },
        held.others,
        zoom,
      );
      move.value = {
        lead: held.id,
        ids: held.ids,
        dx: Math.round(dx + near.dx),
        dy: Math.round(dy + near.dy),
      };
    } else if (held.is === "grip")
      stretch.value = { id: held.id, ...stretched(held.id, dx, dy) };
    else if (held.is === "frame")
      frame.value = {
        x: Math.min(held.x, at.x),
        y: Math.min(held.y, at.y),
        w: Math.abs(at.x - held.x),
        h: Math.abs(at.y - held.y),
      };
  }
  tell(at);
}
/** How much wider and higher a thing may get. */
function stretched(id: string, dx: number, dy: number) {
  const t = byId.value.get(id)!;
  const b = boxOf(t);
  const [min, max] =
    t.type === "group"
      ? [
          [120, 100],
          [20_000, 20_000],
        ]
      : t.type === "note"
        ? [
            [80, 60],
            [1200, 1200],
          ]
        : [
            [160, b.h],
            [600, b.h],
          ];
  const dw = Math.round(clamp(b.w + dx, min![0]!, max![0]!) - b.w);
  if (t.type === "submap")
    return { dw, dh: boxOf({ ...t, w: t.w + dw }).h - b.h };
  return {
    dw,
    dh: Math.round(clamp(b.h + dy, min![1]!, max![1]!) - b.h),
  };
}

async function up(e: PointerEvent) {
  fingers.delete(e.pointerId);
  if (pinch) {
    if (!fingers.size) pinch = null;
    return;
  }
  const h = held;
  held = null;
  if (!h) return;
  dragged = h.moved;
  const at = toMap(view.value, spot(e).x, spot(e).y);
  if (h.is === "tool")
    return void (tool.value === "note" ? addNote : addGroup)(
      close.value.from(at),
    );
  if (h.is === "words") return void toWords();
  if (h.is === "link") {
    const to = h.moved ? reached(at) : "";
    if (!h.moved || !to) {
      const b = nowAt(byId.value.get(h.id)!);
      const side = h.moved ? facing(b, at) : h.side;
      rest();
      adding.value = { from: h.id, side, ...(h.moved && { end: at }) };
    } else if (to === h.id) rest();
    else await join(h.id, to);
    return;
  }
  if (h.is === "end") {
    const [t, to] = [turned.value, h.moved ? reached(at) : ""];
    if (t && to) return turn(t.id, t.end, to);
    rest();
    // Only pressed, it is the arrow that was.
    if (t && !h.moved && twice(t.id)) void toWords();
    return;
  }
  if (h.is === "arrow") {
    const to = reached(at);
    if (h.moved && to && to !== h.id) await join(h.id, to);
    return;
  }
  if (h.is === "frame") {
    const box = frame.value;
    frame.value = null;
    if (box)
      choose(
        drawn.value
          .filter((t) => holds(box, middle(restAt(t))))
          .map((t) => t.id),
      );
    return;
  }
  if (h.is === "grip") {
    const s = stretch.value;
    if (s) void resize(s.id, s.dw, s.dh);
    stretch.value = null;
    return;
  }
  if (!h.moved) {
    if (pending) {
      choose([pending]);
      focusOn(pending);
    } else if (h.is === "pan" && !thingAt(e) && !underPoint(at)) {
      choose([]);
      if (twice("*")) pullBack();
      return;
    }
    pending = "";
    pressed(on);
    on = "";
    return;
  }
  pending = on = "";
  if (h.is === "thing" && move.value) {
    const { dx, dy } = savedMove(move.value);
    pinned = h.id;
    emit("select", h.id);
    // What was moved is at its place at once: nothing is left to shift.
    void shift(move.value.ids, dx, dy);
    move.value = null;
    tell(at);
  }
}
function stop() {
  fingers.clear();
  pinch = held = null;
  pending = "";
  move.value = stretch.value = frame.value = null;
  if (pulling.value) rest();
}

// ---- Dots to pull an arrow from, and what is on an arrow pointed at

const pointed = ref("");
/** The arrow pointed at, and where: its buttons stay there. */
const near = shallowRef<{ id: string; x: number; y: number } | null>(null);
function hover(e: PointerEvent, p: Point) {
  if (e.pointerType === "touch") return;
  const el = e.target as Element;
  if (el.closest("[data-dot], .floating, .menu, .sheet")) return;
  const id = thingAt(e);
  const area =
    byId.value.get(id)?.type === "group" && !el.closest("[data-head]");
  pointed.value = area ? "" : id;
  const arrow = el.closest<HTMLElement>("[data-arrow]")?.dataset.arrow ?? "";
  if (!arrow || tool.value !== "select") near.value = null;
  else if (near.value?.id !== arrow)
    near.value = {
      id: arrow,
      x: clamp(p.x, 48, Math.max(48, size.w - 48)),
      y: Math.max(56, p.y),
    };
}
function away() {
  if (held) return;
  pointed.value = "";
  near.value = null;
}
const nearArrow = computed(() =>
  canEdit.value && !pulling.value && near.value?.id !== arrowPicked.value
    ? here.value.arrows.find((a) => a.id === near.value?.id)
    : undefined,
);
/** Too small on the screen, the dots would hide the thing. */
const dots = computed(() => {
  const t = byId.value.get(pointed.value) ?? one.value;
  if (
    !t ||
    going.value ||
    !canEdit.value ||
    acts.value.some((a) => a.id === t.id) ||
    tool.value !== "select" ||
    pulling.value ||
    adding.value ||
    move.value ||
    stretch.value ||
    editing.value
  )
    return null;
  const b = nowAt(t);
  const { tx, ty, zoom } = view.value;
  if (b.w * zoom < 56 || b.h * zoom < 28) return null;
  return {
    id: t.id,
    sides: SIDES.map((side) => {
      const { x, y } = sideOf(b, side);
      return { side, x: x * zoom + tx, y: y * zoom + ty };
    }),
  };
});
/** The ends of the arrow selected, a little inside: a dot stays free. */
const END = 28;
const ends = computed(() => {
  const way = pickedArrow.value;
  if (!way || !canEdit.value || pulling.value) return [];
  const { tx, ty, zoom } = view.value;
  const on = way.points.map(([x, y]): [number, number] => [
    x * zoom + tx,
    y * zoom + ty,
  ]);
  const places = [on, [...on].reverse()].map((from) => insideOf(from, END));
  if (!places[0] || !places[1]) return [];
  return [
    { end: "from", ...places[0] },
    { end: "to", ...places[1] },
  ];
});

// ---- What to add at the end of an arrow

const adding = shallowRef<{ from: string; side: Side; end?: Point } | null>(
  null,
);
const addAt = computed(() => {
  const t = adding.value && byId.value.get(adding.value.from);
  if (!adding.value || !t) return null;
  const { side, end } = adding.value;
  return end ?? beyond(nowAt(t), side, { w: 0, h: 0 });
});
const menuAt = computed(() => {
  if (!addAt.value) return {};
  const { tx, ty, zoom } = view.value;
  const [x, y] = [addAt.value.x * zoom + tx, addAt.value.y * zoom + ty];
  const [right, low] = [Math.max(8, size.w - 300), Math.max(8, size.h - 320)];
  // Moved up for want of room, it goes beside what the arrow leaves.
  const b = nowAt(byId.value.get(adding.value!.from)!);
  const beside = (b.x + b.w) * zoom + tx + 12;
  return {
    left: `${clamp(y > low && beside <= right ? Math.max(x, beside) : x, 8, right)}px`,
    top: `${clamp(y, 8, low)}px`,
  };
});
function notNow(back: boolean) {
  const from = adding.value?.from;
  // Picking closes it first: what it was for is read right after.
  void nextTick(() => (adding.value = null));
  if (back && from) focusOn(from);
}
function grow(what: string) {
  const a = adding.value;
  const t = a && byId.value.get(a.from);
  if (!a || !t) return;
  const end = a.end && close.value.from(a.end);
  if (what !== "note") return emit("grow", what, a.from, a.side, end);
  const el = noteBeside(t, a.side, end);
  begin(el, [put(arrowTo(t.id, el.id))]);
}
const noteBeside = (t: Thing, side: Side, end?: Point, text = ""): NoteEl => ({
  id: newId("note"),
  type: "note",
  map: props.map.id,
  ...freeSpot(things.value, NOTE, beyond(boxOf(t), side, NOTE, end)),
  ...NOTE,
  text,
  color: "yellow",
});

// ---- Words out of an open page

async function pull(what: "note" | "page", words: string, at?: Point) {
  const t = byId.value.get(openId.value);
  if (!t || !canEdit.value) return;
  const side = at && at.x < middle(nowAt(t)).x ? "left" : "right";
  const end = at && close.value.from(at);
  if (what === "page") return emit("grow", what, t.id, side, end, words);
  const el = noteBeside(t, side, end, words);
  if (await props.maps.change([put(el), put(arrowTo(t.id, el.id))]))
    emit("added", props.facts.nameOf(el));
}
/** Where one was, while words are dragged: an open page fills the screen, and
 * the map steps back to have room for them. */
let nearer: View | null = null;
function dragStart(e: DragEvent) {
  if (!e.dataTransfer?.types.includes(PASSAGE)) return;
  // Moving what is dragged at once would end the drag.
  requestAnimationFrame(() => {
    const t = byId.value.get(openId.value);
    if (!t) return;
    nearer = view.value;
    play(t.id, viewOn(restAt(t), view.value.zoom * 0.6, size));
  });
}
function dragEnd() {
  if (nearer && openId.value) play(openId.value, nearer);
  nearer = null;
}
const carries = (e: DragEvent) =>
  !!e.dataTransfer?.types.includes(PASSAGE) &&
  !(e.target as Element).closest(".sheet");
function dragOver(e: DragEvent) {
  if (!carries(e)) return;
  e.preventDefault();
  e.dataTransfer!.dropEffect = "copy";
}
function drop(e: DragEvent) {
  if (!carries(e)) return;
  e.preventDefault();
  const { x, y } = spot(e);
  void pull("note", e.dataTransfer!.getData(PASSAGE), toMap(view.value, x, y));
}

// ---- Images

const sending = ref(0);
/** The note whose image is being described. */
const describing = ref("");
const alt = ref("");
const replacing = shallowRef<{ id: string; file: File } | null>(null);
const noteOf = (id: string) => {
  const t = byId.value.get(id);
  return t?.type === "note" ? t : undefined;
};
/** The note whose images are listed. */
const listing = ref("");
const listed = computed(() =>
  canEdit.value ? (noteOf(listing.value) ?? null) : null,
);
/** Into that note, or a new one there. */
function takeFiles(files: File[], id = "", at?: Point, how: "add" | "" = "") {
  if (!files.length || !canEdit.value) return;
  if (files.some((f) => !IMAGE_TYPES.includes(f.type)))
    return emit("say", props.w.notAnImage);
  const note = noteOf(id);
  const has = note ? picturesOf(note).length : 0;
  const all = has + files.length;
  if (all > LIMIT.images) return emit("say", props.w.tooManyImages(all));
  if (has === 1 && files.length === 1 && how !== "add")
    replacing.value = { id, file: files[0]! };
  else void addImages(files, id, at);
}
function noteOfImages(images: AppImage[], at?: Point): NoteEl {
  const box = noteFor(images[0]!);
  const open = byId.value.get(openId.value);
  const to = at ?? (open ? beyond(boxOf(open), "right", box) : centre());
  const [, most] = PICTURES_LIMIT.gallery;
  return {
    id: newId("note"),
    type: "note",
    map: props.map.id,
    ...(at
      ? { x: Math.round(at.x - box.w / 2), y: Math.round(at.y - box.h / 2) }
      : freeSpot(things.value, box, to)),
    ...box,
    text: "",
    color: "yellow",
    image: images[0]!.id,
    ...(images.length > 1 && {
      images: images.slice(1).map(({ id }) => ({ image: id, alt: "" })),
      layout: images.length > most ? "logos" : "gallery",
    }),
  };
}
/** How high the words of a note are on the map. */
const wordsOf = (t: NoteEl) =>
  Math.min(
    root.value?.querySelector<HTMLElement>(
      `[data-id="${CSS.escape(t.id)}"] .office-text`,
    )?.offsetHeight ?? Infinity,
    t.h - NOTE_EDGE,
  );
async function addImages(
  files: File[],
  id: string,
  at?: Point,
  instead = false,
) {
  // Said before the images are sent, not after.
  const some = files.map(() => ({ id: "0".repeat(36), width: 4, height: 3 }));
  const full = !id && props.maps.refusal([put(noteOfImages(some, at))]);
  if (full) return emit("say", full);
  sending.value++;
  const added: AppImage[] = [];
  try {
    for (const file of files) added.push(await props.app.addImage(file));
  } catch (e) {
    emit("say", (e as Error).message || props.w.failed);
  } finally {
    sending.value--;
  }
  // Those that came before the one that failed are kept.
  if (!added.length) return;
  const note = noteOf(id);
  if (id ? !note : !props.maps.mapOf(props.map.id))
    return emit("say", props.w.imageNoteGone);
  const el = note ?? noteOfImages(added, at);
  const now = note && !instead ? picturesOf(note) : [];
  const all = [...now, ...added.map(({ id }) => ({ image: id, alt: "" }))];
  if (all.length > LIMIT.images)
    return emit("say", props.w.tooManyImages(all.length));
  const done = await props.maps.change([
    note
      ? {
          op: "patch",
          id,
          fields: {
            ...withPictures(note, all),
            ...(!note.image &&
              note.text.trim() && {
                h: withImage(note, wordsOf(note), added[0]!),
              }),
          },
        }
      : put(el),
  ]);
  if (!done) return;
  // Office passes over a change to what is no longer there.
  if (!noteOf(el.id)) return emit("say", props.w.imageNoteGone);
  if (editing.value || (openId.value && openId.value !== el.id)) return;
  choose([el.id]);
  if (all.length > 1) listing.value = el.id;
  else void describe(el.id);
}
function replace() {
  const { id, file } = replacing.value!;
  replacing.value = null;
  void addImages([file], id, undefined, true);
}
function keepBoth() {
  const { id, file } = replacing.value!;
  replacing.value = null;
  void addImages([file], id);
}
async function describe(id: string) {
  const t = noteOf(id);
  if (!t) return;
  if (editing.value) finish();
  alt.value = t.imageAlt ?? "";
  describing.value = id;
  await nextTick();
  root.value?.querySelector<HTMLInputElement>(".bar input.alt")?.focus();
}
function described(back = false) {
  const t = noteOf(describing.value);
  describing.value = "";
  if (!t) return;
  if (alt.value.trim() !== (t.imageAlt ?? ""))
    void patch(t.id, { imageAlt: alt.value.trim() });
  if (back) focusOn(t.id);
}
/** Takes one off; without its id, the first. */
function noImage(id: string, image?: string) {
  const note = noteOf(id);
  if (!note) return;
  const all = picturesOf(note);
  const at = image ? all.findIndex((p) => p.image === image) : 0;
  if (at < 0) return;
  void patch(
    id,
    withPictures(
      note,
      all.filter((_, i) => i !== at),
    ),
  );
  focusOn(id);
}

const hasFiles = (e: DragEvent) => !!e.dataTransfer?.types.includes("Files");
/** All over the page: a file dropped beside the map would else take its place. */
function filesOver(e: DragEvent) {
  if (!hasFiles(e)) return;
  e.preventDefault();
  const there = canEdit.value && root.value!.contains(e.target as Node);
  e.dataTransfer!.dropEffect = there ? "copy" : "none";
}
function filesDropped(e: DragEvent) {
  if (!hasFiles(e)) return;
  e.preventDefault();
  const el = e.target as Element;
  if (!root.value!.contains(el)) return;
  const id = el.closest(".writing")
    ? editing.value
    : el.closest(".sheet")
      ? openId.value
      : thingAt(e);
  const p = spot(e);
  takeFiles(
    [...e.dataTransfer!.files],
    noteOf(id)?.id,
    close.value.from(toMap(view.value, p.x, p.y)),
  );
}
function pasted(e: ClipboardEvent) {
  const files = [...(e.clipboardData?.files ?? [])];
  const el = e.target as Element | null;
  const field = el?.closest?.("input, textarea, office-text");
  // Office suites put a picture beside the words they copy.
  if (
    !files.length ||
    el?.closest?.("dialog") ||
    (field && e.clipboardData!.types.includes("text/plain"))
  )
    return;
  e.preventDefault();
  const id = editing.value || openId.value || one.value?.id || "";
  takeFiles(files, noteOf(id)?.id);
}
onMounted(() => {
  window.addEventListener("dragover", filesOver);
  window.addEventListener("drop", filesDropped);
  window.addEventListener("paste", pasted);
});
onBeforeUnmount(() => {
  window.removeEventListener("dragover", filesOver);
  window.removeEventListener("drop", filesDropped);
  window.removeEventListener("paste", pasted);
});

function wheel(e: WheelEvent) {
  const el = e.target as Element;
  if (el.closest("textarea, office-text")) return;
  if (el.closest(".sheet .body") && !e.ctrlKey && !e.metaKey) return;
  e.preventDefault();
  steer();
  const p = spot(e);
  if (e.ctrlKey || e.metaKey)
    view.value = zoomAt(
      view.value,
      p.x,
      p.y,
      view.value.zoom * Math.exp(-e.deltaY / 200),
    );
  else
    view.value = {
      ...view.value,
      tx: view.value.tx - (e.shiftKey ? e.deltaY : e.deltaX),
      ty: view.value.ty - (e.shiftKey ? 0 : e.deltaY),
    };
}

const shift = (ids: Iterable<string>, dx: number, dy: number) =>
  dx || dy
    ? props.maps.change(
        [...ids].flatMap((id): AppOp[] => {
          const t = byId.value.get(id);
          return t
            ? [
                {
                  op: "patch",
                  id,
                  fields: { x: Math.round(t.x + dx), y: Math.round(t.y + dy) },
                },
              ]
            : [];
        }),
      )
    : Promise.resolve(true);
function resize(id: string, dw: number, dh: number) {
  const t = byId.value.get(id);
  if (!t || (!dw && !dh)) return Promise.resolve(true);
  const fields = { w: t.w + dw, ...("h" in t && { h: t.h + dh }) };
  return props.maps.change([{ op: "patch", id, fields }]);
}

// ---- What the others see of this person, and the other way round

let shownAt = { x: 0, y: 0 };
function tell(at = shownAt) {
  // With a thing open, places here are not those of the others.
  if (acts.value.length) return;
  shownAt = at;
  const m = move.value;
  const place = close.value.from(at);
  props.app.sendPresence({
    map: props.map.id,
    x: Math.round(place.x),
    y: Math.round(place.y),
    ...(m && { move: { ids: [...m.ids].slice(0, 40), ...savedMove(m) } }),
  });
}
interface Seen {
  map: string;
  x: number;
  y: number;
  move?: { ids: string[]; dx: number; dy: number };
}
const tells = (p: AppPresence) => p.data as Partial<Seen>;
const cursors = useTemplateRef<OfficeCursors>("cursors");
const offPointers = props.app.onPresence((p) => {
  const { map, x, y } = (p.data ?? {}) as Partial<Seen>;
  const here = map === props.map.id && Number.isFinite(x) && Number.isFinite(y);
  cursors.value?.show(p, here ? { x: x!, y: y! } : null);
});
const offPeople = props.app.onPeople((all) => cursors.value?.keep(all));
/** Who writes in what, drawn on a note that is not open here. */
const writers = shallowRef(props.app.editing);
const offEditing = props.app.onEditing(
  () => (writers.value = props.app.editing),
);
onBeforeUnmount(() => {
  offPointers();
  offPeople();
  offEditing();
});
/** How far each thing is from its place: my own move first, then theirs. */
const shifts = computed(() => {
  const by = new Map<string, { dx: number; dy: number }>();
  for (const p of props.others) {
    const m = tells(p).move;
    if (m && Array.isArray(m.ids))
      for (const id of m.ids) by.set(id, { dx: +m.dx || 0, dy: +m.dy || 0 });
  }
  if (move.value) for (const id of move.value.ids) by.set(id, move.value);
  return by;
});
const laid = computed(
  () =>
    new Map(
      things.value.map((t): [string, Box] => {
        const b = boxOf(t);
        const off = offOf(t.id);
        const { dx, dy } = shifts.value.get(t.id) ?? STILL;
        const s = stretch.value?.id === t.id ? stretch.value : { dw: 0, dh: 0 };
        return [
          t.id,
          {
            x: b.x + dx + off.dx,
            y: b.y + dy + off.dy,
            w: b.w + s.dw,
            h: b.h + s.dh,
          },
        ];
      }),
    ),
);
watch(laid, (now) => (lastLaid = now), { flush: "post", immediate: true });
const boxes = computed(() => {
  const placed = new Map(laid.value);
  const small = new Map(
    [...tuck.value.keys()].flatMap((id): [string, Box][] => {
      const b = placed.get(id);
      return b ? [[id, roomFor(foldedBox(b), acts.value)]] : [];
    }),
  );
  for (const t of things.value) {
    const { id } = t;
    let b = roomFor(placed.get(id)!, acts.value, {
      id,
      group: t.type === "group",
    });
    if (small.size)
      for (const g of [id, ...upFrom(inside.value, id)]) {
        const to = small.get(g);
        if (to) b = between(b, to, tuck.value.get(g)!);
      }
    placed.set(id, b);
  }
  return placed;
});
/** How much is still seen of what is in all of these groups. */
const left = (groups: string[]) =>
  groups.reduce((n, g) => n * (1 - (tuck.value.get(g) ?? 0)), 1);
/** A thing keeps its shape on its way into a group: it only gets smaller. */
function drawnAt(t: Thing) {
  const b = nowAt(t);
  const opacity = tuck.value.size ? left(upFrom(inside.value, t.id)) : 1;
  if (opacity === 1)
    return { x: b.x, y: b.y, width: b.w, height: b.h, scale: 1, opacity };
  const own = t.type === "group" && tuck.value.has(t.id) ? b : boxOf(t);
  const scale = 0.3 + 0.7 * opacity;
  const m = middle(b);
  return {
    x: m.x - (own.w * scale) / 2,
    y: m.y - (own.h * scale) / 2,
    width: own.w,
    height: own.h,
    scale,
    opacity,
  };
}
const nowAt = (t: Thing): Box => boxes.value.get(t.id) ?? boxOf(t);
/** Where a place of the map is on this screen. */
function onScreen(place: { x: number; y: number }) {
  const { tx, ty, zoom } = view.value;
  const at = roomFor({ ...close.value.to(place), w: 0, h: 0 }, acts.value);
  return { x: at.x * zoom + tx, y: at.y * zoom + ty };
}
onMounted(() => (cursors.value!.toScreen = onScreen));
watch([view, close, acts], () => cursors.value?.redraw(), { flush: "post" });

// ---- Arrows

/** What is drawn for them: several to or from what a folded group holds are
 * one, and those inside it are none. */
const joins = computed(() => {
  const by = new Map<
    string,
    {
      a: ArrowEl;
      from: Thing;
      to: Thing;
      many: number;
      says: Set<string>;
    }
  >();
  for (const a of here.value.arrows) {
    const from = byId.value.get(seenAs(a.from));
    const to = byId.value.get(seenAs(a.to));
    if (!from || !to || from === to) continue;
    const key = hidden.value.size ? `${from.id}>${to.id}` : a.id;
    const twin = by.get(key);
    const join = twin ?? { a, from, to, many: 0, says: new Set() };
    join.many++;
    if (a.label) join.says.add(a.label);
    if (!twin) by.set(key, join);
  }
  return [...by.values()].map(({ says, ...join }) => ({
    ...join,
    words:
      says.size === 1
        ? [...says][0]!
        : join.many > 1
          ? props.w.arrowsN(join.many)
          : "",
  }));
});
const withPile = (t: Thing) => ({
  ...nowAt(t),
  pile: PILE * (tuck.value.get(t.id) ?? 0),
});
/** The groups arrows go behind, with what a folded one shows below it. */
const covers = computed(() =>
  things.value
    .filter((t) => t.type === "group" && !hidden.value.has(t.id))
    .map(withPile)
    .map(({ pile, ...b }) => ({ ...b, h: b.h + pile })),
);
const arrows = computed(() =>
  joins.value.flatMap(({ a, from, to, many, words }) => {
    const [into, out] = tuck.value.size
      ? [upFrom(inside.value, to.id), upFrom(inside.value, from.id)]
      : [[], []];
    // Hundreds that change at each step would make the move stutter.
    if (things.value.length > 100 && left([...into, ...out]) < 1) return [];
    const opacity = left(out.filter((g) => into.includes(g)));
    const way = wayOf(withPile(from), withPile(to));
    const { parts, label } = behind(way, covers.value);
    return [
      {
        a,
        many,
        words,
        opacity,
        points: way.points,
        d: parts.map(pathOf).join("") + headOf(way.points),
        x: label[0],
        y: label[1],
      },
    ];
  }),
);
/** What each says, which does not change while things move. */
const said = computed(
  () =>
    new Map(
      joins.value.map(({ a, from, to, many }) => {
        const names = [
          props.facts.nameOf(from),
          props.facts.nameOf(to),
        ] as const;
        return [
          a.id,
          many > 1
            ? props.w.arrowsSaid(many, ...names)
            : props.w.arrowSaid(...names, a.label),
        ];
      }),
    ),
);
/** As for things, only those on the screen are drawn. */
const visibleArrows = computed(() => {
  if (arrows.value.length <= 100) return arrows.value;
  const { x, y, w, h } = sight.value;
  return arrows.value.filter(({ a, points }) => {
    if (a.id === arrowPicked.value) return true;
    const xs = points.map((p) => p[0]);
    const ys = points.map((p) => p[1]);
    return (
      Math.min(...xs) < x + w &&
      Math.max(...xs) > x &&
      Math.min(...ys) < y + h &&
      Math.max(...ys) > y
    );
  });
});
const draft = computed(() => {
  const f = byId.value.get(adding.value?.from ?? from.value);
  const at = addAt.value ?? loose.value;
  if (!f || !at) return null;
  const to = byId.value.get(over.value);
  const end = to && to.id !== f.id ? withPile(to) : { ...at, w: 1, h: 1 };
  const ends = [withPile(f), end] as const;
  return turned.value?.end === "from"
    ? wayOf(ends[1], ends[0]).points
    : wayOf(ends[0], ends[1]).points;
});
const pickedArrow = computed(() =>
  arrows.value.find(({ a }) => a.id === arrowPicked.value),
);
const patch = (id: string, fields: Record<string, unknown>) =>
  props.maps.change([{ op: "patch", id, fields }]);
function movePointOf(t: NoteEl, line: number, at: [number, number]) {
  const text = movePoint(t.text, line, at);
  if (chars(text) > LIMIT.note)
    return emit("say", props.w.passageLong(chars(text)));
  void patch(t.id, { text });
}
const tick = (t: NoteEl, n: number, done: boolean) =>
  patch(t.id, { text: tickText(t.text, n, done) });
/** What is typed stays, whatever comes from the others meanwhile. */
const words = ref("");
watch(arrowPicked, (id) => {
  words.value = here.value.arrows.find((a) => a.id === id)?.label ?? "";
});
function label() {
  const a = pickedArrow.value?.a;
  const text = words.value.trim();
  if (a && text !== a.label) void patch(a.id, { label: text });
}
const dropArrow = (id: string) => {
  arrowPicked.value = "";
  near.value = null;
  void props.maps.change([{ op: "del", id }]);
};

// ---- Writing in a note, or a group's name

const editing = ref("");
const editor = useTemplateRef<OfficeText>("editor");
const edited = computed(
  () => byId.value.get(editing.value) as NoteEl | GroupEl | undefined,
);
const limit = computed(() =>
  edited.value?.type === "note" ? LIMIT.note : LIMIT.name,
);
/** The element as it was last here: for who writes in one that goes. */
let written: Thing | undefined;
watch(edited, (t) => t && (written = t), { flush: "sync" });
async function edit(id: string) {
  const t = byId.value.get(id);
  if (!canEdit.value || !t || (t.type !== "note" && t.type !== "group")) return;
  if (editing.value) finish();
  if (editing.value) return;
  editing.value = id;
  show(t);
  await nextTick();
  const field = editor.value;
  if (!field) return;
  field.join(props.app, { id, field: t.type === "note" ? "text" : "title" });
  field.select(field.value.length, field.value.length);
  field.focus();
}
const write = (t: Thing) =>
  t.type === "page" ? emit("write", t.ref) : void edit(t.id);
/** The note whose layout is chosen. */
const laying = ref("");
const arranging = ref("");
const arranged = computed(() => {
  const t = canEdit.value ? noteOf(arranging.value) : null;
  return t?.image ? t : null;
});
const placed = computed(() => (canEdit.value ? noteOf(laying.value) : null));
/** Whether the note that is written has to be scrolled once it is open. */
const long = ref(false);
/** What is typed is kept as it goes, unless it is too long. */
function typed() {
  const text = editor.value?.value ?? "";
  props.app.setUnsaved(chars(text) > limit.value);
}
/** Too long, it stays open with all that was typed. */
function finish(back = false) {
  const t = edited.value;
  const field = editor.value;
  if (!t || !field) return leave();
  const text = field.value;
  if (chars(text) > limit.value) return;
  const end = text.trimEnd().length;
  // Somebody else may be about to write after that space.
  if (end < text.length && !writers.value.has(t.id))
    field.change({ from: end, to: text.length, insert: "" });
  leave();
  if (back) focusOn(t.id);
}
/** Going to the bar beside it is not leaving it, nor to another window: that
 * is known once the focus went there. */
function blurred(e: FocusEvent) {
  const id = editing.value;
  if ((e.relatedTarget as Element | null)?.closest(".bar")) return;
  setTimeout(() => {
    if (document.hasFocus() && editing.value === id && !writingNow()) finish();
  });
}
const writingNow = () => document.activeElement === editor.value;
function look(id: string, fields: Look) {
  void patch(id, { ...fields });
  if (editing.value) void nextTick(() => editor.value?.focus());
}
const formatNote = (what: TextFormat) =>
  editor.value && format(editor.value, what);
function writingKeys(e: KeyboardEvent) {
  if (edited.value?.type === "note") formatKeys(e, editor.value!);
  else if (e.key === "Enter" && !e.isComposing) {
    e.preventDefault();
    e.stopPropagation();
    finish(true);
  }
}
/** Somebody took off what this person writes in: they can have it back. */
function lost() {
  const was = written;
  leave();
  if (was)
    emit("say", props.w.lost(props.w.kinds[was.type]), () => {
      void props.maps.change([put(was)]);
    });
}
/** The field says it while it is open. */
function notTaken(e: Event) {
  if (!(e.target as Element).isConnected)
    emit("say", (e as CustomEvent).detail.why.message || props.w.failed);
}
function leave() {
  editor.value?.leave();
  editing.value = "";
  props.app.setUnsaved(false);
}
onBeforeUnmount(() => editing.value && finish());
const full = computed(() => openSize(size));
const editBox = computed(() => {
  const t = edited.value;
  if (!t) return {};
  const b = nowAt(t);
  const { tx, ty, zoom } = view.value;
  return {
    transform: `translate(${b.x * zoom + tx}px, ${b.y * zoom + ty}px) scale(${zoom})`,
    width: `${b.w}px`,
    ...(t.type === "note" && { height: `${b.h}px` }),
  };
});

// ---- Keyboard

const focusOn = (id: string) =>
  void nextTick(() =>
    root.value
      ?.querySelector<HTMLElement>(`[data-id="${CSS.escape(id)}"]`)
      ?.focus({ preventScroll: true }),
  );
function focused(e: FocusEvent) {
  const id = thingAt(e);
  const t = byId.value.get(id);
  if (t && (e.target as HTMLElement).matches(":focus-visible")) show(t);
}
const WAYS: Record<string, [number, number]> = {
  ArrowLeft: [-1, 0],
  ArrowRight: [1, 0],
  ArrowUp: [0, -1],
  ArrowDown: [0, 1],
};
/** Reads the open thing to its end, then goes on. */
function readOr(down: boolean, go: () => unknown) {
  if (opened()?.reads(down)) opened()!.scroll(down);
  else go();
}
/** With a thing open, or a group in view, keys tell the story: a presenter's
 * remote sends Page Down, which reads to the end first. */
function onStage(e: KeyboardEvent): boolean {
  if (!openId.value && !framed.value) return false;
  if (e.key === "Escape") collapse();
  else if (e.key === "ArrowRight") onward();
  else if (e.key === "ArrowLeft") backward();
  else if (e.key.toLowerCase() === "e" && openId.value)
    write(byId.value.get(openId.value)!);
  else if (e.key === "PageDown") readOr(true, onward);
  else if (e.key === "PageUp") readOr(false, backward);
  else
    return (
      /^Arrow/.test(e.key) && !(e.target as Element).closest(".sheet .body")
    );
  return true;
}
function key(e: KeyboardEvent) {
  if (props.show) return;
  const el = e.target as HTMLElement;
  if (el.closest("input, textarea, office-text")) return;
  const cmd = e.metaKey || e.ctrlKey;
  if (!cmd && !e.altKey && onStage(e)) return e.preventDefault();
  if (el.closest(".sheet") && !cmd) return;
  if (cmd && e.key.toLowerCase() === "z") {
    e.preventDefault();
    settle();
    return void (e.shiftKey ? props.maps.redo() : props.maps.undo());
  }
  if (e.key === "Escape" && (from.value || tool.value !== "select")) {
    e.stopPropagation();
    return rest();
  }
  if (el.closest("button, a")) return;
  const arrow = el.closest<HTMLElement>("[data-arrow]")?.dataset.arrow;
  if (arrow) {
    if (e.key === "Enter" || e.key === " ") {
      e.preventDefault();
      pickArrow(arrow);
      void toWords();
    } else if (canEdit.value && (e.key === "Delete" || e.key === "Backspace"))
      dropArrow(arrow);
    return;
  }
  const id = thingAt(e);
  const t = byId.value.get(id);
  if (!t) {
    if (e.key === "Escape") forget();
    const way = WAYS[e.key];
    if (way) {
      e.preventDefault();
      view.value = {
        ...view.value,
        tx: view.value.tx - way[0] * 60,
        ty: view.value.ty - way[1] * 60,
      };
    }
    return;
  }
  if (e.key === "Enter" || e.key === " ") {
    e.preventDefault();
    if (from.value) return void join(from.value, id, true);
    if (tool.value === "arrow") return void (from.value = id);
    if (e.key === " " || !selected.value.has(id)) return choose([id]);
    return act(t);
  }
  if (e.key === "Escape") return forget();
  if (!canEdit.value) return;
  const ids = selected.value.has(id) ? selected.value : new Set([id]);
  if (e.key === "Delete" || e.key === "Backspace") {
    e.preventDefault();
    settle();
    return emit("takeOff", [...ids]);
  }
  const way = WAYS[e.key];
  if (!way || cmd) return;
  e.preventDefault();
  const step = e.shiftKey ? 40 : 8;
  const [dx, dy] = [way[0] * step, way[1] * step];
  if (e.altKey) {
    if (folds.value.has(id)) return;
    if (move.value || stretch.value?.id !== id) settle();
    const { dw, dh } = stretch.value ?? { dw: 0, dh: 0 };
    stretch.value = { id, ...stretched(id, dw + dx, dh + dy) };
  } else {
    if (stretch.value || nudged !== id) settle();
    nudged = id;
    const was = move.value ?? {
      ids: withInside(ids, things.value),
      lead: id,
      dx: 0,
      dy: 0,
    };
    move.value = { ...was, dx: was.dx + dx, dy: was.dy + dy };
    tell();
  }
  clearTimeout(later);
  later = setTimeout(settle, 400);
}
/** Keys held down are one change, once they rest. */
let nudged = "";
let later: ReturnType<typeof setTimeout> | undefined;
function settle() {
  if (!later) return;
  clearTimeout(later);
  later = undefined;
  const [m, s] = [move.value, stretch.value];
  if (m) {
    const { dx, dy } = savedMove(m);
    pinned = m.lead;
    void shift(m.ids, dx, dy);
  }
  if (s) void resize(s.id, s.dw, s.dh);
  move.value = stretch.value = null;
  nudged = "";
  if (m) tell();
}
onBeforeUnmount(settle);
function forget() {
  choose([]);
  forgetWay();
}
function forgetWay() {
  path.value = [];
  told.value = new Set();
  ended = true;
}
/** A second press on the same thing opens it. The browser's own event names
 * the canvas, which holds the pointer. */
let last = { id: "", at: 0 };
function twice(id: string) {
  const again = !!id && last.id === id && Date.now() - last.at < 450;
  last = again ? { id: "", at: 0 } : { id, at: Date.now() };
  return again;
}
function pressed(id: string) {
  const again = twice(id);
  const t = byId.value.get(id);
  if (!again || !t) return;
  act(t);
}

// ---- Beside the selection

const barAt = computed(() => {
  if (props.show || going.value) return null;
  const { tx, ty, zoom } = view.value;
  let box: Box | null = null;
  const writing = edited.value?.type === "note" ? edited.value : null;
  const said = writing ?? noteOf(describing.value);
  if (said && said.id === openId.value) {
    // In the empty band above its words; one describes under its buttons.
    const b = nowAt(said);
    return {
      right: `${size.w - (b.x + b.w) * zoom - tx + 12}px`,
      top: `${b.y * zoom + ty + (writing ? 8 : 68 * stageZoom(size))}px`,
    };
  }
  if (pickedArrow.value) {
    // Clear of its ends, which may be pulled.
    const ys = pickedArrow.value.points.map(([, y]) => y);
    const y = Math.min(...ys);
    box = { x: pickedArrow.value.x - 60, y, w: 120, h: Math.max(...ys) - y };
  } else if (
    selected.value.size &&
    !move.value &&
    (!editing.value || writing) &&
    !pulling.value &&
    !adding.value &&
    !(openId.value && selected.value.has(openId.value))
  )
    box = unionOf(
      [...selected.value].flatMap((id) => {
        const t = byId.value.get(id);
        return t ? [nowAt(t)] : [];
      }),
    );
  if (!box) return null;
  const top = box.y * zoom + ty;
  const wide = { note: 610, group: 660, page: 320, card: 320, submap: 320 }[
    one.value?.type ?? "page"
  ];
  return {
    left: `${clamp(box.x * zoom + tx, 8, Math.max(8, size.w - wide))}px`,
    // Held by its lower edge: on two lines, it still covers nothing of it.
    ...(top < 74
      ? {
          top: `${clamp((box.y + box.h) * zoom + ty + 20, 8, Math.max(8, size.h - 130))}px`,
        }
      : { bottom: `${Math.max(82, size.h - top + 18)}px` }),
  };
});
const locked = computed(() => !!one.value && shut(one.value));
const actions = computed(() => {
  const t = one.value;
  const stays = t && isShown(t) ? props.w.stays[t.type] : undefined;
  return [
    ...(t?.type === "group"
      ? [
          {
            id: "start",
            label: t.folded ? props.w.startUnfolded : props.w.startFolded,
            hint: props.w.startFoldedHint,
          },
          { id: "own", label: props.w.own, hint: props.w.ownHint },
        ]
      : []),
    {
      id: "off",
      label: stays || !t ? props.w.takeOff : props.w.delete,
      hint: stays,
    },
  ];
});
function more(what: string) {
  const t = one.value;
  if (what === "off") return emit("takeOff", [...selected.value]);
  if (t?.type !== "group") return;
  if (what === "own") return emit("own", t);
  void patch(t.id, { folded: !t.folded });
  if (!t.folded && !folds.value.has(t.id)) fold(t);
}
const staged = computed(() => acts.value.map((a) => a.id).join("\n"));
/** Their arrows, which stay the same on the way. */
const ways = computed(
  () => new Map(staged.value.split("\n").map((id) => [id, waysOf(id)])),
);
const shown = computed(() =>
  acts.value.flatMap((a) => {
    const t = byId.value.get(a.id);
    return t ? [{ t, a }] : [];
  }),
);

/** The story just told, as it can be kept. */
const way = computed(() => path.value.filter((id) => byId.value.has(id)));

defineExpose({
  centre,
  whereNow,
  forward,
  back,
  goIn,
  enter,
  overview,
  forgetWay,
  /** Shows what was just added, selected. */
  async reveal(ids: string[]) {
    await nextTick();
    choose(ids);
    looked = true;
    const all = ids.flatMap((id) => byId.value.get(id) ?? []);
    if (all.length) show(all[0]!);
    focusOn(ids[0]!);
  },
  startArrow(id: string) {
    choose([id], false);
    pickTool("arrow");
    focusOn(id);
  },
});
</script>

<template>
  <div
    ref="root"
    class="canvas"
    :class="[
      `tool-${tool}`,
      {
        moving: move,
        pulling,
        many: things.length > 100,
        far: view.zoom < 0.45,
        afar: view.zoom < 0.27,
        showing: props.show,
      },
    ]"
    :style="props.show ? groundStyle(theme) : undefined"
    role="region"
    :aria-label="map.name"
    aria-describedby="canvas-help"
    @pointerdown="down"
    @pointermove="moved"
    @pointerup="up"
    @pointercancel="stop"
    @click.capture="clicked"
    @pointerleave="away"
    @wheel="wheel"
    @keydown="key"
    @focusin="focused"
    @dragstart="dragStart"
    @dragend="dragEnd"
    @dragover="dragOver"
    @drop="drop"
  >
    <p id="canvas-help" class="sr">{{ w.canvasHelp }}</p>
    <div
      class="layer"
      :style="{
        transform: `translate(${view.tx}px, ${view.ty}px) scale(${view.zoom})`,
      }"
    >
      <ThingBox
        v-for="t in visible.filter((t) => t.type === 'group')"
        :key="t.id"
        :thing="t"
        :name="facts.nameOf(t)"
        :selected="selected.has(t.id)"
        :target="!!from && over === t.id && from !== t.id"
        :editing="editing === t.id"
        :writers="props.show ? undefined : writers.get(t.id)"
        :can-edit="canEdit"
        :open="openId === t.id"
        :told="path.length > 1 && told.has(t.id)"
        :dim="false"
        v-bind="drawnAt(t)"
        :folded="(tuck.get(t.id) ?? 0) > 0.5"
        :count="counts.get(t.id)"
        :w="w"
        :locale="app.context.locale"
      />
      <svg class="arrows" aria-hidden="false">
        <g
          v-for="{ a, d, points, many, opacity } in visibleArrows"
          :key="a.id"
          class="arrow"
          :class="{
            selected: a.id === arrowPicked,
            held: a.id === turned?.id,
            told: told.has(a.id),
            dim: !!openId && a.from !== openId && a.to !== openId,
          }"
          :style="opacity < 1 ? { opacity } : undefined"
          :data-arrow="many > 1 ? undefined : a.id"
          :role="many > 1 ? 'img' : 'button'"
          :tabindex="many > 1 ? undefined : 0"
          :aria-label="said.get(a.id)"
        >
          <path class="wide" :d="d" />
          <path class="line" :d="d" />
          <circle :cx="points[0]![0]" :cy="points[0]![1]" r="4" />
        </g>
        <g v-if="draft" class="draft">
          <path class="line" :d="pathOf(draft)" />
          <path class="arrowhead" :d="headOf(draft)" />
        </g>
        <rect
          v-if="frame"
          class="frame"
          :x="frame.x"
          :y="frame.y"
          :width="frame.w"
          :height="frame.h"
          :stroke-width="1.5 / view.zoom"
        />
      </svg>
      <template
        v-for="{ a, x, y, many, words: says, opacity } in visibleArrows"
        :key="`l-${a.id}`"
      >
        <span
          v-if="says"
          class="label"
          :data-arrow="many > 1 ? undefined : a.id"
          :style="{
            transform: `translate(${x}px, ${y}px) translate(-50%, -50%)`,
            opacity: opacity < 1 ? opacity : undefined,
          }"
          dir="auto"
          >{{ says }}</span
        >
      </template>
      <ThingBox
        v-for="t in visible.filter((t) => t.type !== 'group')"
        :key="t.id"
        :thing="t"
        :page="t.type === 'page' ? facts.pageOf(t.ref) : undefined"
        :card="t.type === 'card' ? facts.cardOf(t.ref) : undefined"
        :column="
          t.type === 'card' && facts.cardOf(t.ref)
            ? facts.columnOf(facts.cardOf(t.ref)!)
            : ''
        "
        :held="t.type === 'submap' ? heldBy(t) : undefined"
        :name="facts.nameOf(t)"
        :selected="selected.has(t.id)"
        :target="!!from && over === t.id && from !== t.id"
        :editing="editing === t.id"
        :writers="props.show ? undefined : writers.get(t.id)"
        :can-edit="canEdit"
        :open="openId === t.id"
        :told="path.length > 1 && told.has(t.id)"
        :dim="!!joined && !joined.has(t.id)"
        v-bind="drawnAt(t)"
        :w="w"
        :locale="app.context.locale"
        :url="firstUrl(t)"
        @take-off="emit('takeOff', [t.id])"
        @no-image="noImage(t.id)"
        @page="follow"
        @link="(url) => emit('link', url)"
        @tick="(n, done) => tick(t as NoteEl, n, done)"
      />
      <OpenThing
        v-for="{ t, a } in shown"
        :key="`open-${t.id}`"
        ref="sheet"
        :thing="t"
        :theme="theme"
        :page="t.type === 'page' ? facts.pageOf(t.ref) : undefined"
        :text="t.type === 'page' ? facts.texts.value.get(t.ref) : undefined"
        :card="t.type === 'card' ? facts.cardOf(t.ref) : undefined"
        :column="
          t.type === 'card' && facts.cardOf(t.ref)
            ? facts.columnOf(facts.cardOf(t.ref)!)
            : ''
        "
        :name="facts.nameOf(t)"
        :box="nowAt(t)"
        :width="a.w"
        :height="a.h"
        :p="a.p"
        v-bind="ways.get(t.id)!"
        :inert="t.id !== openId"
        :presenting="!!props.show"
        :can-edit="canEdit"
        :w="w"
        :locale="app.context.locale"
        :url-of="urlOf"
        @files="(files, how) => takeFiles(files, t.id, undefined, how)"
        @images="listing = t.id"
        @arrange="arranging = t.id"
        @describe="describe(t.id)"
        @no-image="(image) => noImage(t.id, image)"
        @long="(is) => t.id === openId && (long = is)"
        @close="collapse"
        @office="emit('open', t)"
        @write="write(t)"
        @pull="pull"
        @look="(fields) => look(t.id, fields)"
        @layout="laying = t.id"
        @point="(line, at) => movePointOf(t as NoteEl, line, at)"
        @tick="(n, done) => tick(t as NoteEl, n, done)"
        @go="(way) => expand(byId.get(way.to)!)"
        @page="follow"
        @link="(url) => emit('link', url)"
        @press="twice(`open-${t.id}`) && collapse()"
      />
    </div>

    <office-cursors ref="cursors" :hidden="!!props.show" />

    <template v-if="dots">
      <span
        v-for="d in dots.sides"
        :key="d.side"
        class="dot"
        :data-dot="d.side"
        :style="{ transform: `translate(${d.x}px, ${d.y}px)` }"
        :title="w.dot"
        aria-hidden="true"
      />
    </template>
    <span
      v-for="e in ends"
      :key="e.end"
      class="dot end"
      :data-end="e.end"
      :style="{ transform: `translate(${e.x}px, ${e.y}px)` }"
      :title="w.arrowEnd"
      aria-hidden="true"
    />
    <div
      v-if="nearArrow && near"
      class="on-arrow"
      :style="{ transform: `translate(${near.x}px, ${near.y}px)` }"
    >
      <div class="floating">
        <button
          type="button"
          class="square"
          :aria-label="w.reverse"
          :title="w.reverse"
          :disabled="!!twinOf(nearArrow.to, nearArrow.from)"
          @click="reverse(nearArrow)"
        >
          <Icon name="reverse" />
        </button>
        <button
          type="button"
          class="square"
          :aria-label="w.deleteArrow"
          :title="w.deleteArrow"
          @click="dropArrow(nearArrow.id)"
        >
          <Icon name="bin" />
        </button>
      </div>
    </div>
    <div v-if="adding" class="add-here" :style="menuAt" @pointerdown.stop>
      <DropDown
        :key="`${adding.from}-${adding.side}`"
        now
        :label="w.addLinked"
        :choices="[...adds, { id: 'note', label: w.note, icon: 'note' }]"
        @close="notNow"
        @pick="grow"
      />
    </div>

    <div
      v-if="edited"
      class="writing"
      :class="[edited.type, { large: edited.id === openId }]"
      :style="editBox"
    >
      <office-text
        ref="editor"
        plain
        :class="edited.type === 'note' && `c-${edited.color}`"
        :multiline="edited.type === 'note' || null"
        :label="edited.type === 'note' ? w.note : w.groupName"
        :placeholder="edited.type === 'note' ? w.noteEmpty : w.groupName"
        :max="limit"
        @blur="blurred"
        @change="typed"
        @gone="lost"
        @refused="notTaken"
        @keydown.capture="writingKeys"
        @keydown.esc.stop="finish(true)"
      />
    </div>

    <div
      v-if="edited?.type === 'note' && edited.id !== openId"
      class="trial"
      aria-hidden="true"
      :style="{ width: `${full.w}px`, height: `${full.h}px` }"
    >
      <NoteSlide
        :note="edited"
        :theme="theme"
        :url-of="urlOf"
        :width="full.w"
        :height="full.h"
        :can-edit="false"
        :w="w"
        @long="(is) => (long = is)"
      />
    </div>

    <div v-if="!things.length" class="empty">
      <slot name="empty" />
    </div>

    <div
      v-if="barAt && (one || pickedArrow || canEdit)"
      class="bar floating"
      :style="barAt"
    >
      <input
        v-if="describing"
        v-model="alt"
        class="alt"
        type="text"
        :maxlength="LIMIT.alt"
        :aria-label="w.imageShows"
        :placeholder="w.imageShows"
        dir="auto"
        @blur="described()"
        @keydown.enter="described(true)"
        @keydown.esc.stop="described(true)"
      />
      <template v-else-if="pickedArrow">
        <input
          v-if="canEdit"
          v-model="words"
          type="text"
          :maxlength="LIMIT.name"
          :aria-label="w.arrowName"
          :placeholder="w.arrowName"
          dir="auto"
          @change="label"
          @keydown.enter="label"
        />
        <span v-else class="words">{{ said.get(pickedArrow.a.id) }}</span>
        <button
          v-if="canEdit"
          type="button"
          class="square"
          :aria-label="w.reverse"
          :title="w.reverse"
          :disabled="!!twinOf(pickedArrow.a.to, pickedArrow.a.from)"
          @click="reverse(pickedArrow.a)"
        >
          <Icon name="reverse" />
        </button>
        <button
          v-if="canEdit"
          type="button"
          class="text"
          @click="dropArrow(pickedArrow.a.id)"
        >
          {{ w.delete }}
        </button>
      </template>
      <template v-else>
        <template v-if="one && !locked">
          <button v-if="!editing" type="button" class="text" @click="act(one)">
            {{
              one.type !== "group"
                ? w.open
                : folds.has(one.id)
                  ? w.unfold
                  : w.fold
            }}
          </button>
          <button
            v-if="one.type === 'group' && !editing && !folds.has(one.id)"
            type="button"
            class="text"
            @click="expand(one)"
          >
            {{ w.showWhole }}
          </button>
          <button
            v-if="
              canEdit &&
              !editing &&
              (one.type === 'note' || one.type === 'group')
            "
            type="button"
            class="text"
            @click="edit(one.id)"
          >
            {{ one.type === "note" ? w.write : w.rename }}
          </button>
          <button
            v-if="one.type === 'page'"
            type="button"
            class="text"
            @click="emit('links', one.ref)"
          >
            {{ w.links }}
          </button>
          <button
            v-if="one.type === 'note' && canEdit && !editing"
            type="button"
            class="text lay"
            aria-haspopup="dialog"
            @click="laying = one.id"
          >
            <Icon name="layout" />{{ w.layout }}
          </button>
          <Formats
            v-if="editing && one.type === 'note'"
            :w="w"
            @pick="formatNote"
          />
          <p
            v-if="editing && one.type === 'note' && long"
            class="long small"
            role="status"
          >
            {{ w.longNote }}
          </p>
          <ImageTool
            v-if="one.type === 'note' && canEdit"
            :note="one"
            :w="w"
            @files="(files, how) => takeFiles(files, one!.id, undefined, how)"
            @images="listing = one!.id"
            @arrange="arranging = one!.id"
            @describe="describe(one!.id)"
            @take-off="noImage(one!.id)"
          />
          <ThingLook
            v-if="
              (one.type === 'note' || (one.type === 'group' && !editing)) &&
              canEdit
            "
            :thing="one"
            :w="w"
            @look="(fields) => look(one!.id, fields)"
          />
        </template>
        <template v-if="canEdit && !editing">
          <button
            v-if="one"
            type="button"
            class="square"
            :aria-label="w.tools.arrow"
            :title="w.tools.arrow"
            @click="pickTool('arrow')"
          >
            <Icon name="arrow" />
          </button>
          <button
            v-else
            type="button"
            class="square"
            :aria-label="w.tools.group"
            :title="w.tools.group"
            @click="addGroup()"
          >
            <Icon name="group" />
          </button>
          <DropDown
            class="square"
            :label="w.more"
            :choices="actions"
            @pick="more"
          />
        </template>
      </template>
    </div>

    <p v-if="tool === 'arrow'" class="say floating" role="status">
      {{ from ? w.arrowTo : w.arrowFrom }}
    </p>
    <p v-else-if="pulling && loose" class="say floating" role="status">
      {{ turned ? w.dropEnd : w.dropHere }}
    </p>
    <p v-else-if="sending" class="say floating" role="status">
      {{ w.addingImage }}
    </p>
    <LayoutPicker
      v-if="placed"
      :note="placed"
      :theme="theme"
      :url-of="urlOf"
      :w="w"
      @pick="(layout) => patch(placed!.id, { layout })"
      @close="laying = ''"
    />
    <ArrangeImage
      v-if="arranged"
      :note="arranged"
      :theme="theme"
      :url-of="urlOf"
      :w="w"
      @arrange="(fields) => patch(arranged!.id, fields)"
      @close="arranging = ''"
    />
    <ImagesDialog
      v-if="listed"
      :note="listed"
      :sending="!!sending"
      :url-of="urlOf"
      :w="w"
      @change="(all) => patch(listed!.id, withPictures(listed!, all))"
      @files="(files) => takeFiles(files, listed!.id, undefined, 'add')"
      @close="listing = ''"
    />
    <DialogBox
      v-if="replacing"
      :heading="w.replaceTitle"
      :close="w.close"
      @close="replacing = null"
    >
      <p>{{ w.replaceText }}</p>
      <footer>
        <button type="button" class="quiet" @click="replacing = null">
          {{ w.cancel }}
        </button>
        <button type="button" class="quiet" @click="keepBoth">
          {{ w.keepBoth }}
        </button>
        <button type="button" class="main" @click="replace">
          {{ w.replaceImage }}
        </button>
      </footer>
    </DialogBox>

    <div
      v-if="canEdit"
      v-show="!filled && !going"
      class="tools floating"
      role="toolbar"
      :aria-label="w.toolsName"
    >
      <button
        v-for="t in ['select', 'note', 'group', 'arrow'] as const"
        :key="t"
        type="button"
        class="square"
        :aria-label="w.tools[t]"
        :title="w.tools[t]"
        :aria-pressed="tool === t"
        @click="useTool(t, $event.detail === 0)"
      >
        <Icon :name="t" />
      </button>
      <button
        type="button"
        class="square"
        :aria-label="w.tools.undo"
        :title="w.tools.undo"
        :disabled="!maps.canUndo.value"
        @click="maps.undo()"
      >
        <Icon name="undo" />
      </button>
      <button
        v-if="maps.canRedo.value"
        type="button"
        class="square"
        :aria-label="w.tools.redo"
        :title="w.tools.redo"
        @click="maps.redo()"
      >
        <Icon name="redo" />
      </button>
    </div>
    <div
      v-if="
        canEdit &&
        way.length > 1 &&
        !openId &&
        !framed &&
        !editing &&
        tool === 'select' &&
        !pulling
      "
      class="keep floating"
      role="group"
      :aria-label="w.stories"
    >
      <span>{{ w.yourStory(way.length) }}</span>
      <button type="button" class="text" @click="emit('keep', way)">
        {{ w.keepStory }}
      </button>
      <button
        type="button"
        class="square"
        :aria-label="w.forgetStory"
        :title="w.forgetStory"
        @click="forgetWay"
      >
        <Icon name="close" />
      </button>
    </div>
    <div v-if="!props.show" v-show="!filled && !going" class="zoom floating">
      <button
        type="button"
        class="square"
        :aria-label="w.zoomOut"
        :title="w.zoomOut"
        @click="zoomBy(0.8)"
      >
        <Icon name="minus" />
      </button>
      <button
        type="button"
        class="percent"
        :title="w.zoomReset"
        @click="zoomTo(1)"
      >
        {{ Math.round(view.zoom * 100) }}%
      </button>
      <button
        type="button"
        class="square"
        :aria-label="w.zoomIn"
        :title="w.zoomIn"
        @click="zoomBy(1.25)"
      >
        <Icon name="plus" />
      </button>
      <button
        type="button"
        class="square"
        :aria-label="w.fit"
        :title="w.fit"
        @click="pullBack"
      >
        <Icon name="fit" />
      </button>
    </div>
  </div>
</template>
