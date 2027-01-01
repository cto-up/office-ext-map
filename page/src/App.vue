<script setup lang="ts">
import type {
  AppOp,
  AppOpenedFrom,
  AppPresence,
  OfficeApp,
} from "office-ext-sdk";
import type { OfficeToast } from "office-ext-sdk/parts";
import {
  computed,
  nextTick,
  onBeforeUnmount,
  onMounted,
  ref,
  shallowRef,
  useTemplateRef,
  watch,
} from "vue";
import AddDialog, { type Found } from "./AddDialog.vue";
import AddMap from "./AddMap.vue";
import AroundPage from "./AroundPage.vue";
import AskText from "./AskText.vue";
import { writeCanvas } from "./canvasFile";
import DialogBox from "./DialogBox.vue";
import DropDown from "./DropDown.vue";
import HomeMaps from "./HomeMaps.vue";
import { wordsFor } from "./i18n";
import Icon from "./Icon.vue";
import ImportFile from "./ImportFile.vue";
import MapCanvas from "./MapCanvas.vue";
import {
  beyond,
  inReadingOrder,
  type NoteEl,
  boxOf,
  freeSpot,
  middle,
  newId,
  PAGE_W,
  SUBMAP_W,
  unionOf,
  type MapEl,
  type RefEl,
  type SubmapEl,
  type GroupEl,
  type Side,
  type StoryEl,
  type Thing,
} from "./model";
import { ownMap } from "./ownMap";
import OutLine from "./OutLine.vue";
import PresentBar from "./PresentBar.vue";
import StoryPick from "./StoryPick.vue";
import StoryList from "./StoryList.vue";
import { shownAs } from "./layouts";
import ThemeDialog from "./ThemeDialog.vue";
import ThemeEditor from "./ThemeEditor.vue";
import {
  builtIn,
  copyName,
  FONTS,
  partsOfTheme,
  sameTheme,
  themeOf,
  type Theme,
} from "./themes";
import type { Show } from "./story";
import { goInto, type Spot, type Step, type Telling } from "./trail";
import { officeAddress, pathTo, placeOf, type Place } from "./place";
import { useFacts, type Page } from "./useFacts";
import { useImages } from "./useImages";
import { put, useMaps } from "./useMaps";
import { useNet } from "./useNet";
import WholeTeam from "./WholeTeam.vue";

const props = defineProps<{ app: OfficeApp }>();
const { app } = props;
const { locale } = app.context;
const w = wordsFor(locale);

const toast = useTemplateRef<OfficeToast>("toast");
const say = (sentence: string, undo?: () => void) =>
  toast.value?.show(sentence, undo);
const maps = useMaps(app, w, say);
const facts = useFacts(app, w, (id) => maps.mapOf(id)?.name);
const net = useNet(app, w);
const images = useImages(app);
maps.sweep();

// ---- Where the person is

const place = ref<Place>(placeOf(app.context.page?.path ?? ""));
const stopPlace = app.onNavigate((path, { card }) => {
  const to = placeOf(path);
  follow(to.map);
  place.value = to;
  ask.value = null;
  land(card);
});
function go(to: Partial<Place>, replace = false) {
  place.value = { ...place.value, ...to };
  try {
    app.navigate(pathTo(place.value), { replace });
  } catch {
    // An id that an address cannot hold: the map is shown all the same.
  }
}
/** The maps one went into to be on this one, and where one was on each. */
const trail = shallowRef<Step[]>([]);
/** Where one comes back to, until the map is drawn. */
const came = shallowRef<Step | null>(null);
const ways = computed(() =>
  trail.value.flatMap((s) => {
    const name = maps.mapOf(s.map)?.name;
    return name === undefined ? [] : [{ ...s, name }];
  }),
);
/** Its story is over: one comes back to the whole map. */
const quiet = (s: Step | undefined): Step | null =>
  !s ? null : s.show ? { map: s.map, at: s.at, spot: null } : s;
/** By the browser's Back and Forward. */
function follow(to: string) {
  const from = place.value.map;
  if (to === from) return;
  const at = trail.value.findIndex((s) => s.map === to);
  const by = here.value.things.find((t) => t.type === "submap" && t.ref === to);
  came.value = quiet(trail.value[at]);
  if (at >= 0) trail.value = trail.value.slice(0, at);
  else if (by)
    trail.value = goInto(
      trail.value,
      { map: from, at: by.id, spot: canvas.value?.whereNow() ?? null },
      to,
    );
  else trail.value = [];
}
/** The stories of a map that have something to show. */
const tellable = (id: string) => {
  const { things, stories } = maps.of(id);
  const seen = new Set(things.filter((t) => !facts.shut(t)).map((t) => t.id));
  return stories.filter((s) => s.steps.some((step) => seen.has(step)));
};
/** The card one goes in by, while one chooses what to tell. */
const entry = shallowRef<SubmapEl | null>(null);
function into(t: SubmapEl) {
  const stories = tellable(t.ref);
  if (stories.length < 2) return canvas.value?.enter(t, stories[0]?.id ?? "");
  entry.value = t;
  open("which");
}
async function tellIn(story: string) {
  ask.value = null;
  await nextTick();
  if (show.value) canvas.value?.enter(entry.value!, story);
}
function enter(t: SubmapEl, spot: Spot | null, telling?: Telling, story = "") {
  const to = maps.mapOf(t.ref);
  if (!to) return;
  came.value = null;
  const from: Step = { map: place.value.map, at: t.id, spot };
  if (show.value && telling) from.show = { of: show.value, at: telling };
  trail.value = goInto(trail.value, from, t.ref);
  if (show.value) {
    const s = maps.of(to.id).stories.find((s) => s.id === story);
    tell({ map: to.id, name: s?.name ?? to.name, steps: s?.steps });
  }
  go({ map: t.ref, at: "" });
  void nextTick(() =>
    document.querySelector<HTMLElement>(".trail .last")?.focus(),
  );
}
/** The story of one map, and its theme. */
function tell(next: Show) {
  told.value = NOWHERE;
  held.value = themeOf(maps.mapOf(next.map)?.theme, maps.themes.value);
  show.value = next;
}
/** The story one went into this map from. */
const waits = computed(() => {
  const s = show.value && ways.value.at(-1);
  return s && s.map === trail.value.at(-1)?.map && s.show ? s : null;
});
function backToStory(goOn: boolean) {
  const s = waits.value;
  if (!s?.show) return;
  trail.value = trail.value.slice(0, -1);
  came.value = { ...s, show: { ...s.show, goOn } };
  tell(s.show.of);
  go({ map: s.map, at: s.at });
}
/** Out to a map of the trail, where one was on it. */
function leave(to: string) {
  const at = trail.value.findIndex((s) => s.map === to);
  const step = trail.value[at];
  if (!step) return;
  trail.value = trail.value.slice(0, at);
  came.value = quiet(step);
  if (place.value.view === "links") place.value.view = "map";
  go({ map: to, at: place.value.view === "map" ? step.at : "" });
}
const phone = matchMedia("(max-width: 639px)");
const narrow = ref(phone.matches);
const turned = () => (narrow.value = phone.matches);
phone.addEventListener("change", turned);
/** A phone starts with the outline; the map is one touch away. */
const drawnToo = ref(!!place.value.at);

const map = computed(() => maps.mapOf(place.value.map));
const here = computed(() => maps.of(place.value.map));
const view = computed(() =>
  place.value.view === "map" && narrow.value && !drawnToo.value
    ? "outline"
    : place.value.view,
);
const mine = computed(
  () =>
    new Set(
      here.value.things.flatMap((t) => (t.type === "page" ? [t.ref] : [])),
    ),
);
const onMap = (type: string, id: string) =>
  here.value.things.some((t) => t.type === type && "ref" in t && t.ref === id);

const VIEWS = computed(() =>
  narrow.value
    ? (["outline", "map", "links"] as const)
    : (["map", "links", "outline"] as const),
);
const choosing = ref(false);
function look(v: "map" | "links" | "outline") {
  if (v === view.value) return;
  choosing.value = false;
  came.value = null;
  if (v === "links") {
    const t = here.value.things.find((t) => t.id === place.value.at);
    return go({ view: v, at: t?.type === "page" ? t.ref : "" });
  }
  drawnToo.value = v === "map";
  go({ view: v, at: "" });
}

watch(
  () => place.value.map,
  () => maps.forget(),
);
watch(
  () => here.value.things,
  (things) => void facts.learn(things),
  { immediate: true },
);
/** Somebody may have renamed a page: read again, once in a while. */
let read = Date.now();
const FRESH = 60_000;
/** The page last opened to be written: read again whenever it may be done. */
let written = "";
const stopRefresh = app.onRefresh(() => {
  if (written) void facts.readAgain(written);
  if (Date.now() - read < FRESH) return;
  read = Date.now();
  void facts.refresh(here.value.things);
});

// ---- Who else is here

const others = shallowRef(new Map<string, AppPresence>());
const stopPresence = app.onPresence((p) => {
  others.value = new Map(others.value).set(p.connId, p);
});
const stopPeople = app.onPeople((people) => {
  const there = new Set(people.map((p) => p.userId));
  others.value = new Map(
    [...others.value].filter(([, p]) => there.has(p.userId)),
  );
  announce();
});
const announce = () => map.value && app.sendPresence({ map: map.value.id });
watch(() => map.value?.id, announce, { immediate: true });
const near = computed(() =>
  [...others.value.values()].filter(
    (p) =>
      map.value && (p.data as { map?: string } | null)?.map === map.value.id,
  ),
);
onBeforeUnmount(() => {
  phone.removeEventListener("change", turned);
  stopPlace();
  stopRefresh();
  stopPresence();
  stopPeople();
  facts.stop();
  images.stop();
  maps.stop();
});

// ---- What is asked

type Ask =
  | "card"
  | "add"
  | "existing"
  | "submap"
  | "new"
  | "rename"
  | "remove"
  | "import"
  | "text"
  | "connect"
  | "keep"
  | "stories"
  | "which"
  | "theme"
  | "making"
  | "story";
const ask = ref<Ask | null>(null);
const about = shallowRef<Thing | null>(null);
const refused = ref("");
const busy = ref(false);
const canvas = useTemplateRef<InstanceType<typeof MapCanvas>>("canvas");
function open(what: Ask, thing: Thing | null = null) {
  refused.value = "";
  about.value = thing;
  ask.value = what;
}

const mapChoices = computed(() => [
  ...maps.maps.value.map((m) => ({
    id: m.id,
    label: m.name,
    on: m.id === place.value.map,
  })),
  { id: "*", label: w.allMaps },
  ...(app.canEdit ? [{ id: "+", label: w.newMap }] : []),
  ...maps.shownOn(place.value.map).map(({ map, at }) => ({
    id: `>${map.id}/${at}`,
    label: map.name,
    theme: w.shownOn,
  })),
]);
function change(id: string) {
  if (id === "+") return open("new");
  if (id.startsWith(">")) {
    const to = placeOf(id.slice(1));
    return openMap(to.map, to.at);
  }
  openMap(id === "*" ? "" : id);
}
function openMap(id: string, at = "", replace = false) {
  drawnToo.value = !!at;
  choosing.value = false;
  trail.value = [];
  came.value = null;
  go({ map: id, view: "map", at }, replace);
}
/** The card whose button opened the page: shown on its map, or added to one.
 * Back then returns to the card. */
const landed = shallowRef({ id: "", title: "" });
const spots = computed(
  () =>
    new Map(
      maps.maps.value.flatMap((m) => {
        const there = maps
          .of(m.id)
          .things.find((t) => t.type === "card" && t.ref === landed.value.id);
        return there ? [[m.id, there.id] as const] : [];
      }),
    ),
);
function land(card: AppOpenedFrom["card"]) {
  if (!card) return;
  landed.value = card;
  const [only, ...others] = spots.value;
  if (only && !others.length) openMap(...only, true);
  else if (only || app.canEdit) open("card");
  else say(w.cardNowhere(card.title));
}
onMounted(() => land(app.context.card));
async function showCard(m: MapEl, fresh = false) {
  const at = spots.value.get(m.id);
  if (at) ask.value = null;
  if (at) return openMap(m.id, at, true);
  const { id, title } = landed.value;
  if (fresh) {
    refused.value = maps.refusal([put(m)]);
    if (refused.value || !(await maps.change([put(m)]))) return;
  }
  openMap(m.id, "", true);
  drawnToo.value = true;
  stem.value = null;
  await nextTick();
  await addFound([{ type: "card", ref: id, title, where: "" }]);
}
const more = computed(() => [
  ...(app.canEdit ? [{ id: "rename", label: w.rename }] : []),
  { id: "export", label: w.exportFile },
  ...(app.canEdit ? [{ id: "import", label: w.importFile }] : []),
  { id: "refresh", label: w.refresh },
  ...(app.canEdit ? [{ id: "remove", label: w.remove, danger: true }] : []),
]);
function act(id: string) {
  if (id === "export") return void save();
  if (id === "refresh") return void facts.refresh(here.value.things);
  open(id as Ask);
}

async function make(name: string) {
  busy.value = true;
  const { id, why } = await maps.make(name);
  busy.value = false;
  refused.value = why ?? "";
  if (!id) return;
  ask.value = null;
  openMap(id);
}
async function rename(name: string) {
  busy.value = true;
  const done = await maps.rename(map.value!, name);
  busy.value = false;
  if (done) ask.value = null;
}
async function remove() {
  const gone = map.value!;
  ask.value = null;
  if (await maps.remove(gone)) openMap("");
}
function made(id: string, name: string) {
  ask.value = null;
  openMap(id);
  say(w.imported(name));
}

// ---- Presenting, and the stories that are kept

const show = shallowRef<Show | null>(null);
/** While one presents, the theme stays, whoever chooses another. */
const held = shallowRef<Theme | null>(null);
/** The same one until it differs: what it is drawn on is measured again. */
const theme = computed<Theme>((was) => {
  const now = held.value ?? themeOf(map.value?.theme, maps.themes.value);
  return was && was.id === now.id && sameTheme(was, now) ? was : now;
});
const themeName = (t: Theme) => (builtIn(t.id) ? w.builtIn[t.id][0]! : t.name);
// Measured before its font is there, a note would be seen to change size.
watch(
  () => theme.value.font,
  (font) =>
    void document.fonts
      ?.load(`${FONTS[font].weight} 1em ${FONTS[font].family}`)
      .catch(() => {}),
  { immediate: true },
);
const NOWHERE = { n: 0, of: 0, name: "", whole: true, into: false };
const told = shallowRef(NOWHERE);
const presentChoices = computed(() => {
  const { stories } = here.value;
  return [
    ...stories.map((s) => ({
      id: s.id,
      label: s.name,
      hint: w.steps(s.steps.length),
    })),
    { id: "*", label: w.followArrows, hint: w.followHint },
    ...(app.canEdit && stories.length
      ? [{ id: "edit", label: w.editStories }]
      : []),
    ...(app.canEdit
      ? [{ id: "theme", label: w.themeIs(themeName(theme.value)) }]
      : []),
  ];
});
function present(id: string) {
  if (id === "edit") return open("stories");
  if (id === "theme") return openThemes();
  const story = here.value.stories.find((s) => s.id === id);
  if (story && !story.steps.some((id) => mayShow(id))) return say(w.storyEmpty);
  const from = view.value === "map" ? place.value.at : "";
  if (view.value !== "map") look("map");
  tell({
    map: map.value!.id,
    name: story?.name ?? map.value!.name,
    ...(story ? { steps: story.steps } : { from }),
  });
  // Not every browser has it, as on a phone: the page is then as large as it was.
  void document.documentElement.requestFullscreen?.().catch(() => {});
}
const mayShow = (id: string) => {
  const t = here.value.things.find((t) => t.id === id);
  return !!t && !facts.shut(t);
};
const presentButton = () =>
  document.querySelector<HTMLElement>(".top .present");
function endShow() {
  if (!show.value) return;
  if (ask.value === "which") ask.value = null;
  show.value = null;
  held.value = null;
  if (document.fullscreenElement) void document.exitFullscreen();
  void nextTick(() => presentButton()?.focus());
}
/** The browser's own way out of full screen, as Escape, ends it too. */
const screened = () => {
  if (!document.fullscreenElement) endShow();
  else if (!show.value) void document.exitFullscreen();
};
document.addEventListener("fullscreenchange", screened);
onBeforeUnmount(() =>
  document.removeEventListener("fullscreenchange", screened),
);
watch(
  () => [map.value?.id, view.value],
  () =>
    (map.value?.id !== show.value?.map || view.value !== "map") && endShow(),
);

/** The notes that the themes are drawn with: the first that says something,
 * two others that look different, and ours for those the map has not. */
const samples = computed(() => {
  const blank = { id: "", type: "note", map: "", x: 0, y: 0, w: 0, h: 0 };
  const ours = w.themeSamples(map.value?.name ?? "");
  const made = (["title", "number", "columns"] as const).map(
    (layout, i): NoteEl => ({
      ...(blank as NoteEl),
      ...{ layout, text: ours[i]! },
      color: (["blue", "yellow", "orange"] as const)[i]!,
    }),
  );
  const seen = new Set<string>();
  const notes = inReadingOrder(here.value.things).filter(
    (t): t is NoteEl => t.type === "note" && !!t.text.trim(),
  );
  const all = [...notes, ...made].filter((n) => {
    const { layout } = shownAs(n);
    return !seen.has(layout) && seen.add(layout);
  });
  return all.slice(0, 3);
});
let themeWas = "";
function openThemes() {
  themeWas = map.value?.theme ?? "";
  open("theme");
}
const useTheme = (theme: string): AppOp => ({
  op: "patch",
  id: place.value.map,
  fields: { theme },
});
const pickTheme = (theme: string) => maps.change([useTheme(theme)]);
function leaveThemes() {
  ask.value = null;
  void nextTick(() => presentButton()?.focus());
}
/** Said once the dialog no longer covers it. */
function closeThemes() {
  leaveThemes();
  if (theme.value.id !== themeOf(themeWas, maps.themes.value).id)
    say(w.themeSet(themeName(theme.value)), () => void pickTheme(themeWas));
}
const making = shallowRef<{ from: Theme; fresh: boolean } | null>(null);
function makeTheme() {
  const taken = [
    ...maps.themes.value.map((t) => t.name),
    ...Object.values(w.builtIn).map(([name]) => name!),
  ];
  const name = copyName(themeName(theme.value), taken);
  making.value = { from: { ...theme.value, name }, fresh: true };
  open("making");
}
function editTheme(from: Theme) {
  making.value = { from, fresh: false };
  open("making");
}
async function saveTheme(made: Theme, fresh: boolean) {
  const fields = partsOfTheme(made);
  const id = fresh ? newId("theme") : made.id;
  // Beside the one that somebody else changed meanwhile.
  if (
    fresh &&
    !making.value?.fresh &&
    maps.themes.value.some((t) => t.name === fields.name)
  )
    fields.name = copyName(
      fields.name,
      maps.themes.value.map((t) => t.name),
    );
  const ops: AppOp[] = fresh
    ? [put({ id, type: "theme", ...fields }), useTheme(id)]
    : [{ op: "patch", id, fields }];
  refused.value = maps.refusal(ops);
  if (refused.value) return;
  busy.value = true;
  const done = await maps.change(ops);
  busy.value = false;
  if (done) open("theme");
  else refused.value = w.failed;
}
async function removeTheme({ id, name }: Theme) {
  const n = maps.usedBy(id);
  leaveThemes();
  if (await maps.change([{ op: "del", id }]))
    say(w.themeDeleted(name, n), () => void maps.undo());
}

const kept = shallowRef<string[]>([]);
const story = shallowRef<StoryEl | null>(null);
function askKeep(steps: string[]) {
  kept.value = steps;
  open("keep");
}
async function keep(name: string) {
  const el: StoryEl = {
    id: newId("story"),
    type: "story",
    map: place.value.map,
    name,
    steps: kept.value,
  };
  refused.value = maps.refusal([put(el)]);
  if (refused.value) return;
  ask.value = null;
  if (!(await maps.change([put(el)]))) return;
  canvas.value?.forgetWay();
  say(w.storyKept(name), () => void maps.undo());
}
function askStory(s: StoryEl) {
  story.value = s;
  open("story");
}
async function renameStory(name: string) {
  const { id } = story.value!;
  if (await maps.change([{ op: "patch", id, fields: { name } }]))
    ask.value = null;
}
async function removeStory({ id, name }: StoryEl) {
  ask.value = null;
  if (await maps.change([{ op: "del", id }]))
    say(w.storyDeleted(name), () => void maps.undo());
}

// ---- Things to add

const addChoices = [
  { id: "page", label: w.newPage, hint: w.newPageHint, icon: "page" as const },
  {
    id: "existing",
    label: w.existing,
    hint: w.existingHint,
    icon: "find" as const,
  },
  {
    id: "submap",
    label: w.aMap,
    hint: w.aMapHint,
    icon: "submap" as const,
  },
];
/** The arrow that what is added goes at the end of. */
interface Stem {
  from: string;
  side: Side;
  end?: { x: number; y: number };
  /** Chosen in that page: the text of the new one, which goes under it. */
  words?: string;
}
const stem = shallowRef<Stem | null>(null);
function add(id: string, at: Stem | null = null) {
  stem.value = at;
  if (id === "existing" || id === "submap") return open(id);
  if (ask.value === "add") ask.value = null;
  void create("");
}

type Shown = RefEl | SubmapEl;
type Ref = Pick<Shown, "type" | "ref">;
/** Next to each other, near the middle of what is seen. */
function placeAll(refs: Ref[], at?: { x: number; y: number }): Shown[] {
  const all = [...here.value.things];
  const start = at ?? canvas.value?.centre() ?? middle(unionOf(all.map(boxOf)));
  return refs.map((r) => {
    const el: Shown = {
      id: newId(r.type),
      ...r,
      map: place.value.map,
      x: 0,
      y: 0,
      w: r.type === "submap" ? SUBMAP_W : PAGE_W,
    };
    Object.assign(el, freeSpot(all, boxOf(el), start));
    all.push(el);
    return el;
  });
}
/** Those things where an arrow left off, and the arrows to them. */
function placeAt(refs: Ref[], at: Stem | null): { els: Shown[]; ops: AppOp[] } {
  const t = at && here.value.things.find((t) => t.id === at.from);
  if (!at || !t) return { els: placeAll(refs), ops: [] };
  const size = boxOf(placeAll(refs.slice(0, 1))[0]!);
  const els = placeAll(refs, beyond(boxOf(t), at.side, size, at.end));
  return {
    els,
    ops: els.map((el) =>
      put({
        id: newId("arrow"),
        type: "arrow",
        map: place.value.map,
        from: t.id,
        to: el.id,
        label: "",
      }),
    ),
  };
}
const sayAdded = (title: string) => say(w.added(title), () => void maps.undo());
async function added(els: Shown[], title: string, ops: AppOp[] = []) {
  if (!(await maps.change([...els.map(put), ...ops]))) return false;
  if (canvas.value) await canvas.value.reveal(els.map((e) => e.id));
  else sayAdded(title);
  return true;
}
async function addFound(picked: Found[]) {
  const { els, ops } = placeAt(
    picked.map(({ type, ref }) => ({ type, ref })),
    stem.value,
  );
  ask.value = null;
  await nextTick();
  await added(els, picked.map((p) => p.title).join(", "), ops);
}

async function addMap(shown: MapEl, fresh = false) {
  const { els, ops } = placeAt([{ type: "submap", ref: shown.id }], stem.value);
  const all = [...(fresh ? [put(shown)] : []), ...ops];
  refused.value = maps.refusal([...all, ...els.map(put)]);
  if (refused.value) return;
  ask.value = null;
  await nextTick();
  await added(els, shown.name, all);
}

/** What is in a group goes to a map of its own. */
async function own(group: GroupEl) {
  const { theme, notebook, parent } = map.value!;
  const name = group.title.trim() || w.group;
  const { card, ops } = ownMap(group, here.value, {
    ...maps.newMap(name),
    ...(theme && { theme }),
    ...(notebook && { notebook }),
    ...(parent && { parent }),
  });
  if (!(await maps.change(ops))) return;
  await canvas.value?.reveal([card.id]);
  say(w.ownMade(name), () => void maps.undo());
}

async function create(title: string) {
  const at = map.value;
  if (!at) return;
  const end = stem.value;
  const from = here.value.things.find((t) => end?.words && t.id === end.from);
  const under = from?.type === "page" ? from : null;
  // Said before the page is written, not after.
  const trial = placeAt([{ type: "page", ref: "0".repeat(36) }], end);
  const full = maps.refusal([...trial.els.map(put), ...trial.ops]);
  if (full) return say(full);
  try {
    const page = await app.action<{
      id: string;
      title: string;
      notebookId?: string;
      parentId?: string | null;
    }>("pages.create", {
      title,
      markdown: end?.words ?? "",
      notebooks: "shared",
      ...(under
        ? { parentId: under.ref }
        : {
            ...(at.notebook && { notebookId: at.notebook }),
            ...(at.parent && { parentId: at.parent }),
          }),
    });
    ask.value = null;
    await nextTick();
    const { els, ops } = placeAt([{ type: "page", ref: page.id }], end);
    // The page that is read stays open.
    if (under) {
      if (await maps.change([...els.map(put), ...ops])) sayAdded(page.title);
      return;
    }
    await added(els, page.title, ops);
    if (page.notebookId)
      void maps.remember(at, page.notebookId, page.parentId ?? "");
  } catch (e) {
    if ((e as { code?: string }).code !== "cancelled")
      say((e as Error).message || w.failed);
  }
}

/** From Links: beside the page in the middle, joined the way they link. */
async function addNear(
  page: { id: string; title: string },
  way: "from" | "to" | null,
) {
  const mid =
    way &&
    here.value.things.find(
      (t) => t.type === "page" && t.ref === place.value.at,
    );
  const b = mid && boxOf(mid);
  const [el] = placeAll(
    [{ type: "page", ref: page.id }],
    b
      ? {
          x: middle(b).x + (way === "from" ? -1 : 1) * (b.w + 96),
          y: middle(b).y,
        }
      : undefined,
  );
  const arrow: AppOp[] = mid
    ? [
        put({
          id: newId("arrow"),
          type: "arrow",
          map: place.value.map,
          from: way === "from" ? el!.id : mid.id,
          to: way === "from" ? mid.id : el!.id,
          label: "",
        }),
      ]
    : [];
  if (await maps.change([put(el!), ...arrow]))
    sayAdded(page.title || w.untitled);
}

// ---- What is done with a thing

async function tried(run: () => Promise<unknown>) {
  try {
    await run();
  } catch (e) {
    if ((e as { code?: string }).code !== "cancelled")
      say((e as Error).message || w.failed);
  }
}
const openThing = (t: Thing) => {
  if (t.type === "page") void tried(() => app.openPage(t.ref));
  if (t.type === "card") void tried(() => app.openCard(t.ref));
  if (t.type === "submap") enter(t, null);
};
/** Its text is already read here: the page itself, not beside the map. */
const goToThing = (t: Thing) =>
  t.type === "page"
    ? void tried(() => app.openPage(t.ref, { whole: true }))
    : openThing(t);
const openPage = (id: string) => void tried(() => app.openPage(id));
function writePage(id: string) {
  written = id;
  void tried(() => app.openPage(id, { write: true }));
}

/** Off the map, with its arrows: the page or the card itself stays. */
async function takeOff(ids: string[]) {
  const gone = new Set(ids);
  const ops: AppOp[] = [
    ...here.value.arrows.filter((a) => gone.has(a.from) || gone.has(a.to)),
    ...here.value.things.filter((t) => gone.has(t.id)),
  ].map(({ id }) => ({ op: "del", id }));
  if (place.value.view === "map" && gone.has(place.value.at))
    go({ at: "" }, true);
  if (await maps.change(ops)) say(w.taken(ids.length), () => void maps.undo());
}
async function write(text: string) {
  const t = about.value!;
  const fields = t.type === "note" ? { text } : { title: text };
  if (await maps.change([{ op: "patch", id: t.id, fields }])) ask.value = null;
}
async function connect(to: Thing) {
  const from = about.value!;
  ask.value = null;
  if (here.value.arrows.some((a) => a.from === from.id && a.to === to.id))
    return say(w.sameArrow);
  await maps.change([
    put({
      id: newId("arrow"),
      type: "arrow",
      map: place.value.map,
      from: from.id,
      to: to.id,
      label: "",
    }),
  ]);
}

async function save() {
  await facts.refresh(here.value.things);
  if (facts.failed.value) return;
  const text = writeCanvas(
    here.value.things,
    here.value.arrows,
    (t) =>
      t.type === "page" || t.type === "card"
        ? (facts.titleOf(t) ?? null)
        : facts.nameOf(t),
    w.locked.page,
    officeAddress(),
  );
  await tried(async () => {
    await app.action("file.save", {
      name: map.value!.name.replace(/[/\\]/g, "-"),
      type: "canvas",
      text,
    });
    say(w.exported);
  });
}
</script>

<template>
  <main :class="{ narrow }">
    <template v-if="!map">
      <p v-if="place.map" class="note" role="status">{{ w.gone }}</p>
      <HomeMaps
        :maps="maps"
        :can-edit="app.canEdit"
        :w="w"
        :locale="locale"
        @open="openMap($event)"
        @made="openMap($event)"
        @make="open('new')"
        @import="open('import')"
      />
    </template>
    <template v-else>
      <div v-if="!show" class="top">
        <nav v-if="ways.length" class="trail" :aria-label="w.cameFrom">
          <DropDown
            v-if="ways.length > 1"
            class="square"
            :label="w.cameFrom"
            :choices="
              ways.slice(0, -1).map((s) => ({ id: s.map, label: s.name }))
            "
            @pick="leave"
          />
          <button
            type="button"
            class="last"
            :aria-label="w.goBack(ways.at(-1)!.name)"
            :title="w.goBack(ways.at(-1)!.name)"
            @click="leave(ways.at(-1)!.map)"
          >
            <Icon v-if="narrow" name="before" />
            <span v-else dir="auto">{{ ways.at(-1)!.name }}</span>
          </button>
          <Icon v-if="!narrow" name="after" />
        </nav>
        <DropDown class="name" :choices="mapChoices" @pick="change">
          <h1 dir="auto">{{ map.name }}</h1>
          <Icon name="down" />
        </DropDown>
        <nav class="views" :aria-label="w.views">
          <button
            v-for="v in VIEWS"
            :key="v"
            type="button"
            :aria-current="view === v ? 'page' : undefined"
            @click="look(v)"
          >
            <Icon :name="v" />{{ w[v] }}
          </button>
        </nav>
        <office-people v-if="near.length" :people="near" />
        <DropDown
          v-if="here.things.length && view !== 'links'"
          :class="['present', narrow ? 'square' : 'quiet']"
          end
          :label="narrow ? w.present : undefined"
          :choices="presentChoices"
          @pick="present"
          ><Icon name="play" /><template v-if="!narrow">{{
            w.present
          }}</template></DropDown
        >
        <DropDown
          v-if="app.canEdit && !narrow"
          class="main"
          end
          :choices="addChoices"
          @pick="add"
          ><Icon name="plus" />{{ w.add }}</DropDown
        >
        <DropDown
          class="square"
          end
          :label="w.more"
          :choices="more"
          @pick="act"
        />
      </div>
      <p v-if="facts.failed.value" class="note wrong" role="alert">
        {{ facts.failed.value }}
        <button type="button" class="text" @click="facts.refresh(here.things)">
          {{ w.retry }}
        </button>
      </p>
      <MapCanvas
        v-if="view === 'map'"
        ref="canvas"
        :key="map.id"
        :app="app"
        :map="map"
        :theme="theme"
        :maps="maps"
        :facts="facts"
        :images="images"
        :at="place.at"
        :came="came"
        :others="near"
        :show="show"
        :nested="!!waits"
        :w="w"
        :adds="addChoices"
        @grow="
          (what, from, side, end, words) =>
            add(what, { from, side, end, words })
        "
        @added="sayAdded"
        @say="say"
        @step="told = $event"
        @end="endShow"
        @keep="askKeep"
        @write="writePage"
        @select="(id) => id !== place.at && go({ at: id }, true)"
        @open="goToThing"
        @enter="enter"
        @into="into"
        @arrived="came = null"
        @out="backToStory"
        @own="own"
        @page="openPage"
        @link="(url) => void tried(() => app.openLink(url))"
        @links="(page) => go({ view: 'links', at: page })"
        @take-off="takeOff"
      >
        <template #empty>
          <h2>{{ w.emptyTitle }}</h2>
          <p class="muted">{{ w.emptyText }}</p>
          <div v-if="app.canEdit" class="starts">
            <button
              v-for="c in addChoices"
              :key="c.id"
              type="button"
              @click="add(c.id)"
            >
              <Icon :name="c.icon" />
              <span
                ><span class="said">{{ c.label }}</span
                ><span class="muted small">{{ c.hint }}</span></span
              >
            </button>
          </div>
        </template>
      </MapCanvas>
      <OutLine
        v-else-if="view === 'outline'"
        :map="map.id"
        :maps="maps"
        :facts="facts"
        :can-edit="app.canEdit"
        :w="w"
        :locale="locale"
        @open="openThing"
        @show="(id) => ((drawnToo = true), go({ view: 'map', at: id }))"
        @edit="open('text', $event)"
        @connect="open('connect', $event)"
        @take-off="takeOff"
        @own="own"
        @drop-arrow="(id) => maps.change([{ op: 'del', id }])"
      >
        <template #empty
          ><p class="note muted">
            {{ w.emptyMap }} {{ w.emptyText }}
          </p></template
        >
      </OutLine>
      <div v-else class="links">
        <div class="seg" role="group" :aria-label="w.linksName">
          <button
            type="button"
            :aria-pressed="!!place.at || choosing"
            @click="!place.at && (choosing = true)"
          >
            {{ w.around }}
          </button>
          <button
            type="button"
            :aria-pressed="!place.at && !choosing"
            @click="((choosing = false), place.at && go({ at: '' }))"
          >
            {{ w.team }}
          </button>
        </div>
        <AroundPage
          v-if="place.at || choosing"
          :app="app"
          :facts="facts"
          :at="place.at"
          :mine="mine"
          :map-name="map.name"
          :can-edit="app.canEdit"
          :w="w"
          @go="(id) => go({ at: id })"
          @open="openPage"
          @add="(p: Page, way) => addNear(p, way)"
        />
        <WholeTeam
          v-else
          :app="app"
          :store="net"
          :mine="mine"
          :narrow="narrow"
          :can-edit="app.canEdit"
          :w="w"
          @around="(id) => go({ at: id })"
          @open="openPage"
          @add="(p) => addNear(p, null)"
        />
      </div>
      <PresentBar
        v-if="show"
        :title="show.name"
        :at="told"
        :w="w"
        @back="canvas?.back()"
        @next="canvas?.forward()"
        :out="waits?.name ?? ''"
        @whole="canvas?.overview()"
        @into="canvas?.goIn()"
        @out="backToStory(false)"
        @end="endShow"
      />
      <div v-else-if="narrow && app.canEdit && view !== 'links'" class="foot">
        <button type="button" class="main" @click="open('add')">
          <Icon name="plus" />{{ w.add }}
        </button>
      </div>
    </template>

    <DialogBox
      v-if="ask === 'add'"
      :heading="w.add"
      :close="w.close"
      @close="ask = null"
    >
      <div class="starts">
        <button
          v-for="c in addChoices"
          :key="c.id"
          type="button"
          @click="add(c.id)"
        >
          <Icon :name="c.icon" />
          <span
            ><span class="said">{{ c.label }}</span
            ><span class="muted small">{{ c.hint }}</span></span
          >
        </button>
      </div>
    </DialogBox>
    <AddDialog
      v-else-if="ask === 'existing'"
      :app="app"
      :facts="facts"
      :on-map="onMap"
      :w="w"
      @close="ask = null"
      @add="addFound"
      @create="create"
    />
    <AddMap
      v-else-if="ask === 'card'"
      :maps="maps.maps.value.filter((m) => !spots.size || spots.has(m.id))"
      :holds="maps.holds"
      :on-map="() => false"
      :refused="refused"
      :heading="(spots.size ? w.cardOnSome : w.cardOnNone)(landed.title)"
      :only="!!spots.size"
      :w="w"
      @close="ask = null"
      @add="showCard($event)"
      @make="(name) => showCard(maps.newMap(name), true)"
    />
    <AddMap
      v-else-if="ask === 'submap' && map"
      :maps="maps.maps.value.filter((m) => m.id !== map!.id)"
      :holds="maps.holds"
      :on-map="(id) => onMap('submap', id)"
      :refused="refused"
      :w="w"
      @close="ask = null"
      @add="addMap"
      @make="(name) => addMap(maps.newMap(name), true)"
    />
    <AskText
      v-else-if="ask === 'new' || ask === 'rename'"
      :key="ask"
      :heading="ask === 'new' ? w.newMap : w.rename"
      :label="ask === 'new' ? w.about : w.name"
      :value="ask === 'new' ? '' : map?.name"
      :action="ask === 'new' ? w.make : w.save"
      :refused="refused"
      :busy="busy"
      :w="w"
      @close="ask = null"
      @done="$event && (ask === 'new' ? make($event) : rename($event))"
    />
    <AskText
      v-else-if="ask === 'keep'"
      :heading="w.keepTitle"
      :label="w.keepName"
      :action="w.save"
      :refused="refused"
      :w="w"
      @close="ask = null"
      @done="keep"
    />
    <AskText
      v-else-if="ask === 'story' && story"
      :heading="w.rename"
      :label="w.name"
      :value="story.name"
      :action="w.save"
      :w="w"
      @close="ask = null"
      @done="renameStory"
    />
    <ThemeDialog
      v-else-if="ask === 'theme' && map"
      :map="map.name"
      :note="samples[0]!"
      :url-of="images.urlOf"
      :own="maps.themes.value"
      :used-by="maps.usedBy"
      :chosen="theme.id"
      :w="w"
      @close="closeThemes"
      @pick="pickTheme"
      @make="makeTheme"
      @edit="editTheme"
      @remove="removeTheme"
    />
    <ThemeEditor
      v-else-if="ask === 'making' && making && map"
      :from="making.from"
      :fresh="making.fresh"
      :now="maps.themes.value.find((t) => t.id === making!.from.id)"
      :by="maps.changedBy(making.from.id)"
      :used-by="maps.usedBy(making.from.id)"
      :notes="samples"
      :url-of="images.urlOf"
      :refused="refused"
      :busy="busy"
      :w="w"
      @close="open('theme')"
      @save="saveTheme"
      @unsaved="(on) => app.setUnsaved(on)"
    />
    <StoryPick
      v-else-if="ask === 'which' && entry"
      :map="maps.mapOf(entry.ref)?.name ?? ''"
      :stories="tellable(entry.ref)"
      :w="w"
      @close="ask = null"
      @pick="tellIn"
    />
    <StoryList
      v-else-if="ask === 'stories'"
      :stories="here.stories"
      :w="w"
      @close="ask = null"
      @rename="askStory"
      @remove="removeStory"
    />
    <AskText
      v-else-if="ask === 'text' && about"
      :heading="about.type === 'note' ? w.note : w.group"
      :label="about.type === 'note' ? w.noteText : w.groupName"
      :value="
        about.type === 'note'
          ? about.text
          : about.type === 'group'
            ? about.title
            : ''
      "
      :long="about.type === 'note'"
      optional
      :action="w.save"
      :w="w"
      @close="ask = null"
      @done="write"
    />
    <DialogBox
      v-else-if="ask === 'connect' && about"
      :heading="w.chooseThing(facts.nameOf(about))"
      :close="w.close"
      @close="ask = null"
    >
      <ul class="found" :aria-label="w.things">
        <li
          v-for="t in here.things.filter((t) => t.id !== about!.id)"
          :key="t.id"
        >
          <button type="button" class="row" @click="connect(t)">
            <Icon :name="t.type" /><span class="said grow" dir="auto">{{
              facts.nameOf(t)
            }}</span>
          </button>
        </li>
      </ul>
    </DialogBox>
    <DialogBox
      v-else-if="ask === 'remove' && map"
      :heading="w.removeTitle(map.name)"
      :close="w.close"
      @close="ask = null"
    >
      <p>{{ w.removeText }}</p>
      <p v-if="maps.shownOn(map.id).length">
        {{ w.removeShown(maps.shownOn(map.id).length) }}
      </p>
      <footer>
        <button type="button" class="quiet" @click="ask = null">
          {{ w.cancel }}
        </button>
        <button type="button" class="main destroy" @click="remove">
          {{ w.remove }}
        </button>
      </footer>
    </DialogBox>
    <ImportFile
      v-else-if="ask === 'import'"
      :app="app"
      :maps="maps"
      :facts="facts"
      :w="w"
      @close="ask = null"
      @made="made"
    />
    <office-toast ref="toast" />
  </main>
</template>
