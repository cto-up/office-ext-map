<script setup lang="ts">
import type { AppOp, AppPresence, OfficeApp } from "office-ext-sdk";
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
import { tickText, type TextFormat } from "office-ext-sdk/text";
import DropDown, { type Choice } from "./DropDown.vue";
import Formats from "./Formats.vue";
import Icon from "./Icon.vue";
import NoteLook from "./NoteLook.vue";
import type { Words } from "./i18n";
import {
  around,
  beyond,
  boxOf,
  chars,
  clamp,
  facing,
  fit,
  freeSpot,
  GROUP,
  groupsOf,
  holds,
  inReadingOrder,
  LIMIT,
  middle,
  newId,
  NOTE,
  pathOf,
  sideOf,
  SIDES,
  snap,
  toMap,
  unionOf,
  wayOf,
  withInside,
  zoomAt,
  type ArrowEl,
  type Box,
  type GroupEl,
  type MapEl,
  type NoteEl,
  type Side,
  type Thing,
  type View,
} from "./model";
import OpenThing, { type Way } from "./OpenThing.vue";
import { PASSAGE } from "./PassageBar.vue";
import {
  ease,
  openSize,
  roomFor,
  stageZoom,
  travel,
  viewOn,
  type Opening,
} from "./stage";
import ThingBox from "./ThingBox.vue";
import type { Facts } from "./useFacts";
import { put, type Maps } from "./useMaps";
import { format, formatKeys } from "./writing";

const props = defineProps<{
  app: OfficeApp;
  map: MapEl;
  maps: Maps;
  facts: Facts;
  /** The thing the address names. */
  at: string;
  others: AppPresence[];
  w: Words;
  /** What may be added at the end of an arrow, beside a note. */
  adds: Choice[];
}>();
const emit = defineEmits<{
  select: [id: string];
  open: [thing: Thing];
  page: [id: string];
  link: [url: string];
  links: [page: string];
  takeOff: [ids: string[]];
  /** A new thing at the end of an arrow from this one. */
  grow: [what: string, from: string, side: Side, end?: Point, words?: string];
  /** A page, to be written beside the map. */
  write: [page: string];
  added: [title: string];
}>();
type Point = { x: number; y: number };

const canEdit = computed(() => props.app.canEdit);
const here = computed(() => props.maps.of(props.map.id));
const things = computed(() => here.value.things);
const byId = computed(() => new Map(things.value.map((t) => [t.id, t])));
/** Groups lie under all the rest, the largest at the bottom. */
const drawn = computed(() => {
  const groups = things.value
    .filter((t) => t.type === "group")
    .sort((a, b) => b.w * b.h - a.w * a.h);
  return [
    ...groups,
    ...inReadingOrder(things.value.filter((t) => t.type !== "group")),
  ];
});

// ---- What is seen

const root = useTemplateRef<HTMLElement>("root");
const size = reactive({ w: 800, h: 600 });
const view = ref<View>({ tx: 0, ty: 0, zoom: 1 });
let looked = false;
function measure() {
  const r = root.value!.getBoundingClientRect();
  if (!r.width) return;
  size.w = r.width;
  size.h = r.height;
  // Made larger to present, what is open stays in the middle.
  const t = byId.value.get(openId.value);
  if (t && !steered && !playing) view.value = viewFor(t);
  if (!looked && things.value.length) first();
}
function first() {
  looked = true;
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

function fitAll() {
  view.value = fit(unionOf(things.value.map(boxOf)), size.w, size.h);
}
function lookAt(t: Thing) {
  const { x, y } = middle(boxOf(t));
  const zoom = Math.max(view.value.zoom, 0.6);
  view.value = { zoom, tx: size.w / 2 - x * zoom, ty: size.h / 2 - y * zoom };
}
/** Moves the view only when the thing is out of it. */
function show(t: Thing) {
  if (playing || openId.value) return;
  const b = boxOf(t);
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
let home: View | null = null;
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
const calm = matchMedia("(prefers-reduced-motion: reduce)");

function steer() {
  riding = false;
  steered = true;
  filled.value = false;
  framed.value = "";
}
const viewFor = (t: Thing) => viewOn(boxOf(t), stageZoom(size), size);
function opening(t: Thing, p: number): Opening {
  const box = boxOf(t);
  const { w, h } = t.type === "group" ? box : openSize(size);
  return { id: t.id, p, box, w: Math.max(w, box.w), h: Math.max(h, box.h) };
}
/** Opens this one, closes the one before, and goes there, all in one move. */
function play(id: string, to: View | null) {
  cancelAnimationFrame(playing);
  const trip = to && travel(view.value, to, size);
  const start = new Map(acts.value.map((a) => [a.id, a.p]));
  if (id && !start.has(id)) start.set(id, 0);
  openId.value = id;
  riding = !!trip;
  filled.value = !!id && riding;
  const ms = calm.matches ? 0 : (trip?.ms ?? 480);
  const began = performance.now();
  const step = (now: number) => {
    const t = ms ? clamp((now - began) / ms, 0, 1) : 1;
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
    playing = t < 1 ? requestAnimationFrame(step) : 0;
  };
  step(began);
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

const shut = (t: Thing) =>
  (t.type === "page" || t.type === "card") && props.facts.titleOf(t) === null;
/** Opens a thing in the middle; a group is shown whole. `back` is a step
 * back on the way: it is not told twice. */
function expand(t: Thing, { back = false } = {}) {
  if (shut(t)) return;
  if (editing.value) finish();
  settle();
  rest();
  const was = openId.value || framed.value;
  if (!was) {
    home = view.value;
    steered = false;
    if (ended) {
      path.value = [];
      told.value = new Set();
    }
    ended = false;
  }
  if (!back && was !== t.id) {
    const way = here.value.arrows.find(
      (a) =>
        (a.from === was && a.to === t.id) || (a.to === was && a.from === t.id),
    );
    path.value = [...path.value, t.id];
    told.value = new Set([...told.value, t.id, ...(way ? [way.id] : [])]);
  }
  choose([t.id]);
  if (t.type === "group") {
    play("", fit(boxOf(t), size.w, size.h, 1.6));
    framed.value = t.id;
    return focusOn(t.id);
  }
  framed.value = "";
  play(t.id, viewFor(t));
  void nextTick(() => opened()?.focus());
}
const opened = () => sheet.value?.find((s) => s.id() === openId.value);
/** Back to its place, and the view to where it was. */
function collapse() {
  const id = openId.value || framed.value;
  if (!id) return;
  framed.value = "";
  play("", steered ? null : home);
  focusOn(id);
}
/** The whole map, with the way of the story on it. */
function pullBack() {
  framed.value = "";
  steered = false;
  ended = true;
  play("", fit(unionOf(things.value.map(boxOf)), size.w, size.h));
}
const endOf = (arrow: ArrowEl, end: "from" | "to"): Way[] => {
  const t = byId.value.get(arrow[end]);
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
  const place = new Map(drawn.value.map((t, i) => [t.id, i]));
  const sorted = (ways: Way[]) =>
    ways.sort((a, b) => place.get(a.to)! - place.get(b.to)!);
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
/** Along an arrow: first where the story has not been. */
function onward() {
  const ways = waysOf(openId.value || framed.value).after.filter(
    (w) => !w.locked,
  );
  const way = ways.find((w) => !told.value.has(w.to)) ?? ways[0];
  if (way) expand(byId.value.get(way.to)!);
}
/** The way one came. */
function backward() {
  const been = path.value.filter((id) => byId.value.has(id));
  if (been.length < 2) return;
  path.value = been.slice(0, -1);
  expand(byId.value.get(been.at(-2)!)!, { back: true });
}
/** What an arrow joins to the open thing, which stays bright. */
const joined = computed(() => {
  if (!openId.value) return null;
  const all = new Set([openId.value]);
  for (const a of here.value.arrows) {
    if (a.from === openId.value) all.add(a.to);
    if (a.to === openId.value) all.add(a.from);
  }
  return all;
});
watch(things, () => {
  if (openId.value && !byId.value.has(openId.value)) play("", null);
  else if (acts.value.length && !playing)
    acts.value = acts.value.flatMap((a) => {
      const t = byId.value.get(a.id);
      return t ? [opening(t, a.p)] : [];
    });
});
watch(size, () => {
  if (!playing)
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
/** Only what is on the screen is drawn, and what is held. */
const visible = computed(() => {
  const box = sight.value;
  if (things.value.length <= 100) return drawn.value;
  return drawn.value.filter((t) => {
    const b = boxOf(t);
    return (
      selected.value.has(t.id) ||
      (b.x < box.x + box.w &&
        box.x < b.x + b.w &&
        b.y < box.y + box.h &&
        box.y < b.y + b.h)
    );
  });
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
const centre = () => toMap(view.value, size.w / 2, size.h / 2);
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
  if (el.closest("button, input, textarea, .sheet")) return;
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
    | "from"
    | "to"
    | undefined;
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
      from: boxOf(byId.value.get(id)!),
      others: things.value.filter((t) => !ids.has(t.id)).map(boxOf),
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
  return {
    dw: Math.round(clamp(b.w + dx, min![0]!, max![0]!) - b.w),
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
    return void (tool.value === "note" ? addNote(at) : addGroup(at));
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
        things.value
          .filter((t) => holds(box, middle(boxOf(t))))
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
    const { ids, dx, dy } = move.value;
    emit("select", h.id);
    // What was moved is at its place at once: nothing is left to shift.
    void shift(ids, dx, dy);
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
  const on = way.points.map(([x, y]) => ({
    x: x * zoom + tx,
    y: y * zoom + ty,
  }));
  const inside = (a: Point, b: Point) => {
    const far = Math.hypot(b.x - a.x, b.y - a.y);
    return far < END
      ? b
      : {
          x: a.x + ((b.x - a.x) * END) / far,
          y: a.y + ((b.y - a.y) * END) / far,
        };
  };
  const long = on
    .slice(1)
    .reduce((sum, p, i) => sum + Math.hypot(p.x - on[i]!.x, p.y - on[i]!.y), 0);
  if (long < 3 * END) return [];
  return [
    { end: "from", ...inside(on[0]!, on[1]!) },
    { end: "to", ...inside(on.at(-1)!, on.at(-2)!) },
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
  return end ?? beyond(boxOf(t), side, { w: 0, h: 0 });
});
const menuAt = computed(() => {
  if (!addAt.value) return {};
  const { tx, ty, zoom } = view.value;
  const [x, y] = [addAt.value.x * zoom + tx, addAt.value.y * zoom + ty];
  const [right, low] = [Math.max(8, size.w - 300), Math.max(8, size.h - 260)];
  // Moved up for want of room, it goes beside what the arrow leaves.
  const b = boxOf(byId.value.get(adding.value!.from)!);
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
  if (what !== "note") return emit("grow", what, a.from, a.side, a.end);
  const el = noteBeside(t, a.side, a.end);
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

async function pull(what: "note" | "page", words: string, end?: Point) {
  const t = byId.value.get(openId.value);
  if (!t || !canEdit.value) return;
  const side = end && end.x < boxOf(t).x + boxOf(t).w / 2 ? "left" : "right";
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
    play(t.id, viewOn(boxOf(t), view.value.zoom * 0.6, size));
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

function wheel(e: WheelEvent) {
  const el = e.target as Element;
  if (el.closest("textarea")) return;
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
  props.app.sendPresence({
    map: props.map.id,
    x: Math.round(at.x),
    y: Math.round(at.y),
    ...(m && { move: { ids: [...m.ids].slice(0, 40), dx: m.dx, dy: m.dy } }),
  });
}
interface Seen {
  x: number;
  y: number;
  move?: { ids: string[]; dx: number; dy: number };
}
const seen = (p: AppPresence) => p.data as Partial<Seen>;
/** How far each thing is from its place: my own move first, then theirs. */
const shifts = computed(() => {
  const by = new Map<string, { dx: number; dy: number }>();
  for (const p of props.others) {
    const m = seen(p).move;
    if (m && Array.isArray(m.ids))
      for (const id of m.ids) by.set(id, { dx: +m.dx || 0, dy: +m.dy || 0 });
  }
  if (move.value) for (const id of move.value.ids) by.set(id, move.value);
  return by;
});
const STILL = { dx: 0, dy: 0 };
const boxes = computed(
  () =>
    new Map(
      things.value.map((t): [string, Box] => {
        const b = boxOf(t);
        const { dx, dy } = shifts.value.get(t.id) ?? STILL;
        const s = stretch.value?.id === t.id ? stretch.value : { dw: 0, dh: 0 };
        const box = {
          x: b.x + dx,
          y: b.y + dy,
          w: b.w + s.dw,
          h: b.h + s.dh,
        };
        return [
          t.id,
          acts.value.length
            ? roomFor(box, acts.value, { id: t.id, group: t.type === "group" })
            : box,
        ];
      }),
    ),
);
const nowAt = (t: Thing): Box => boxes.value.get(t.id) ?? boxOf(t);
const pointers = computed(() =>
  props.others.flatMap((p) => {
    const { x, y } = seen(p);
    if (typeof x !== "number" || typeof y !== "number") return [];
    const { tx, ty, zoom } = view.value;
    const at = roomFor({ x, y, w: 0, h: 0 }, acts.value);
    return [
      {
        id: p.connId,
        name: p.name,
        color: p.color,
        x: at.x * zoom + tx,
        y: at.y * zoom + ty,
      },
    ];
  }),
);

// ---- Arrows

const arrows = computed(() =>
  here.value.arrows.flatMap((a) => {
    const [f, t] = [byId.value.get(a.from), byId.value.get(a.to)];
    if (!f || !t) return [];
    const way = wayOf(nowAt(f), nowAt(t));
    return [
      {
        a,
        points: way.points,
        d: pathOf(way.points),
        x: way.label[0],
        y: way.label[1],
      },
    ];
  }),
);
/** What each says, which does not change while things move. */
const said = computed(
  () =>
    new Map(
      here.value.arrows.map((a) => [
        a.id,
        props.w.arrowSaid(
          props.facts.nameOf(byId.value.get(a.from)),
          props.facts.nameOf(byId.value.get(a.to)),
          a.label,
        ),
      ]),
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
  if (!f || !at) return "";
  const to = byId.value.get(over.value);
  const end = to && to.id !== f.id ? nowAt(to) : { ...at, w: 1, h: 1 };
  const ends = [nowAt(f), end] as const;
  return pathOf(
    turned.value?.end === "from"
      ? wayOf(ends[1], ends[0]).points
      : wayOf(ends[0], ends[1]).points,
  );
});
const pickedArrow = computed(() =>
  arrows.value.find(({ a }) => a.id === arrowPicked.value),
);
const patch = (id: string, fields: Record<string, unknown>) =>
  props.maps.change([{ op: "patch", id, fields }]);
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
const text = ref("");
const editor = useTemplateRef<HTMLTextAreaElement | HTMLInputElement>("editor");
const edited = computed(
  () => byId.value.get(editing.value) as NoteEl | GroupEl | undefined,
);
const limit = computed(() =>
  edited.value?.type === "note" ? LIMIT.note : LIMIT.name,
);
async function edit(id: string) {
  const t = byId.value.get(id);
  if (!canEdit.value || !t || (t.type !== "note" && t.type !== "group")) return;
  editing.value = id;
  text.value = t.type === "note" ? t.text : t.title;
  show(t);
  await nextTick();
  editor.value?.focus();
  props.app.setUnsaved(true);
}
const write = (t: Thing) =>
  t.type === "page" ? emit("write", t.ref) : void edit(t.id);
/** Too long, it stays open with all that was typed. */
function finish(back = false) {
  const t = edited.value;
  if (!t) return leave();
  if (chars(text.value) > limit.value) return;
  const was = t.type === "note" ? t.text : t.title;
  const now = t.type === "note" ? text.value.trimEnd() : text.value.trim();
  if (now !== was)
    void patch(t.id, t.type === "note" ? { text: now } : { title: now });
  leave();
  if (back) focusOn(t.id);
}
/** Going to the bar beside it is not leaving it. */
function blurred(e: FocusEvent) {
  if (!(e.relatedTarget as Element | null)?.closest(".bar")) finish();
}
function look(id: string, fields: Partial<NoteEl>) {
  void patch(id, fields);
  if (editing.value) void nextTick(() => editor.value?.focus());
}
const formatNote = (what: TextFormat) =>
  format(editor.value as HTMLTextAreaElement, what);
function leave() {
  editing.value = "";
  props.app.setUnsaved(false);
}
onBeforeUnmount(() => editing.value && finish());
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
/** With a thing open, or a group in view, keys tell the story: a presenter's
 * remote sends Page Down, which reads to the end first. */
function onStage(e: KeyboardEvent): boolean {
  if (!openId.value && !framed.value) return false;
  if (e.key === "Escape") collapse();
  else if (e.key === "ArrowRight") onward();
  else if (e.key === "ArrowLeft") backward();
  else if (e.key.toLowerCase() === "e" && openId.value)
    write(byId.value.get(openId.value)!);
  else if (e.key === "PageDown" || e.key === "PageUp") {
    const down = e.key === "PageDown";
    if (opened()?.reads(down)) opened()!.scroll(down);
    else if (down) onward();
    else backward();
  } else
    return (
      /^Arrow/.test(e.key) && !(e.target as Element).closest(".sheet .body")
    );
  return true;
}
function key(e: KeyboardEvent) {
  const el = e.target as HTMLElement;
  if (el.closest("input, textarea")) return;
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
    return expand(t);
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
    if (move.value || stretch.value?.id !== id) settle();
    const { dw, dh } = stretch.value ?? { dw: 0, dh: 0 };
    stretch.value = { id, ...stretched(id, dw + dx, dh + dy) };
  } else {
    if (stretch.value || nudged !== id) settle();
    nudged = id;
    const was = move.value ?? {
      ids: withInside(ids, things.value),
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
  if (m) void shift(m.ids, m.dx, m.dy);
  if (s) void resize(s.id, s.dw, s.dh);
  move.value = stretch.value = null;
  nudged = "";
  if (m) tell();
}
onBeforeUnmount(settle);
function forget() {
  choose([]);
  path.value = [];
  told.value = new Set();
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
  if (t.id === framed.value) pullBack();
  else expand(t);
}

// ---- Beside the selection

const barAt = computed(() => {
  const { tx, ty, zoom } = view.value;
  let box: Box | null = null;
  const writing = edited.value?.type === "note" ? edited.value : null;
  if (writing && writing.id === openId.value) {
    // In the empty band above its words.
    const b = nowAt(writing);
    return {
      right: `${size.w - (b.x + b.w) * zoom - tx + 12}px`,
      top: `${b.y * zoom + ty + 8}px`,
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
  const wide = one.value?.type === "note" ? 460 : 320;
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
  const stays =
    t?.type === "page" || t?.type === "card"
      ? props.w.stays[t.type]
      : undefined;
  return [
    {
      id: "off",
      label: stays || !t ? props.w.takeOff : props.w.delete,
      hint: stays,
    },
  ];
});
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

defineExpose({
  centre,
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
      },
    ]"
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
        :can-edit="canEdit"
        :open="openId === t.id"
        :told="path.length > 1 && told.has(t.id)"
        :dim="false"
        :x="nowAt(t).x"
        :y="nowAt(t).y"
        :width="nowAt(t).w"
        :height="nowAt(t).h"
        :w="w"
        :locale="app.context.locale"
      />
      <svg class="arrows" aria-hidden="false">
        <defs>
          <marker
            id="tip"
            viewBox="0 0 8 8"
            refX="7"
            refY="4"
            markerWidth="8"
            markerHeight="8"
            markerUnits="userSpaceOnUse"
            orient="auto"
          >
            <path d="M0 0L8 4L0 8z" />
          </marker>
        </defs>
        <g
          v-for="{ a, d } in visibleArrows"
          :key="a.id"
          class="arrow"
          :class="{
            selected: a.id === arrowPicked,
            held: a.id === turned?.id,
            told: told.has(a.id),
            dim: !!openId && a.from !== openId && a.to !== openId,
          }"
          :data-arrow="a.id"
          role="button"
          tabindex="0"
          :aria-label="said.get(a.id)"
        >
          <path class="wide" :d="d" />
          <path class="line" :d="d" marker-end="url(#tip)" />
        </g>
        <path
          v-if="draft"
          class="line draft"
          :d="draft"
          marker-end="url(#tip)"
        />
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
      <template v-for="{ a, x, y } in visibleArrows" :key="`l-${a.id}`">
        <span
          v-if="a.label"
          class="label"
          :data-arrow="a.id"
          :style="{
            transform: `translate(${x}px, ${y}px) translate(-50%, -50%)`,
          }"
          dir="auto"
          >{{ a.label }}</span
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
        :name="facts.nameOf(t)"
        :selected="selected.has(t.id)"
        :target="!!from && over === t.id && from !== t.id"
        :editing="editing === t.id"
        :can-edit="canEdit"
        :open="openId === t.id"
        :told="path.length > 1 && told.has(t.id)"
        :dim="!!joined && !joined.has(t.id)"
        :x="nowAt(t).x"
        :y="nowAt(t).y"
        :width="nowAt(t).w"
        :height="nowAt(t).h"
        :w="w"
        :locale="app.context.locale"
        @take-off="emit('takeOff', [t.id])"
        @page="follow"
        @link="(url) => emit('link', url)"
        @tick="(n, done) => tick(t as NoteEl, n, done)"
      />
      <OpenThing
        v-for="{ t, a } in shown"
        :key="`open-${t.id}`"
        ref="sheet"
        :thing="t"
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
        :p="a.p"
        v-bind="ways.get(t.id)!"
        :inert="t.id !== openId"
        :can-edit="canEdit"
        :w="w"
        :locale="app.context.locale"
        @close="collapse"
        @office="emit('open', t)"
        @write="write(t)"
        @pull="pull"
        @look="(fields) => patch(t.id, fields)"
        @tick="(n, done) => tick(t as NoteEl, n, done)"
        @go="(way) => expand(byId.get(way.to)!)"
        @page="follow"
        @link="(url) => emit('link', url)"
        @press="twice(`open-${t.id}`) && collapse()"
      />
    </div>

    <div
      v-for="p in pointers"
      :key="p.id"
      class="pointer"
      :style="{ transform: `translate(${p.x}px, ${p.y}px)` }"
      aria-hidden="true"
    >
      <svg viewBox="0 0 16 16"><path d="M2 2l4.500 12 2-5 5-2z" /></svg>
      <span :style="{ borderColor: p.color }">{{ p.name }}</span>
    </div>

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
      <textarea
        v-if="edited.type === 'note'"
        ref="editor"
        v-model="text"
        :class="`c-${edited.color}`"
        :aria-label="w.note"
        :aria-invalid="chars(text) > limit || undefined"
        aria-describedby="writing-size"
        :placeholder="w.noteEmpty"
        dir="auto"
        @blur="blurred"
        @keydown="formatKeys"
        @keydown.esc.stop="finish(true)"
      />
      <input
        v-else
        ref="editor"
        v-model="text"
        type="text"
        :aria-label="w.groupName"
        :aria-invalid="chars(text) > limit || undefined"
        aria-describedby="writing-size"
        :placeholder="w.groupName"
        dir="auto"
        @blur="finish()"
        @keydown.esc.stop="finish(true)"
        @keydown.enter="finish(true)"
      />
      <p
        id="writing-size"
        class="over"
        :role="chars(text) > limit ? 'alert' : undefined"
      >
        <template v-if="chars(text) > limit">{{
          edited.type === "note"
            ? w.tooMany.note(chars(text))
            : w.tooMany.name(chars(text))
        }}</template>
      </p>
    </div>

    <div v-if="!things.length" class="empty">
      <slot name="empty" />
    </div>

    <div
      v-if="barAt && (one || pickedArrow || canEdit)"
      class="bar floating"
      :style="barAt"
    >
      <template v-if="pickedArrow">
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
          <button
            v-if="one.type !== 'group' && !editing"
            type="button"
            class="text"
            @click="expand(one)"
          >
            {{ w.open }}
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
          <Formats
            v-if="editing && one.type === 'note'"
            :w="w"
            @pick="formatNote"
          />
          <NoteLook
            v-if="one.type === 'note' && canEdit"
            :note="one"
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
            @pick="emit('takeOff', [...selected])"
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

    <div
      v-if="canEdit"
      v-show="!filled"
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
        :disabled="!maps.undos.value.length"
        @click="maps.undo()"
      >
        <Icon name="undo" />
      </button>
      <button
        v-if="maps.redos.value.length"
        type="button"
        class="square"
        :aria-label="w.tools.redo"
        :title="w.tools.redo"
        @click="maps.redo()"
      >
        <Icon name="redo" />
      </button>
    </div>
    <div v-show="!filled" class="zoom floating">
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
