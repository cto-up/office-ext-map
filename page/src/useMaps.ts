import type { AppElement, AppOp, OfficeApp } from "office-ext-sdk";
import { computed, ref, shallowRef } from "vue";
import type { Draft } from "./canvasFile";
import type { Words } from "./i18n";
import {
  chars,
  LIMIT,
  newId,
  sorted,
  timeOf,
  type ArrowEl,
  type El,
  type Held,
  type MapEl,
  type Thing,
} from "./model";
import { builtIn } from "./themes";

export type Say = (sentence: string, undo?: () => void) => void;

/** What Office takes in one post, and how many posts in ten seconds, a few
 * kept for the person who goes on working. */
const OPS = 20;
const POSTS = 20;
const POST_WINDOW = 10_000;
const DAY = 86_400_000;
const NONE: Held = { things: [], arrows: [], stories: [] };
const bytes = (v: unknown) => new Blob([JSON.stringify(v)]).size;

export const put = ({ id, ...element }: El): AppOp => ({
  op: "put",
  id,
  element: element as unknown as AppElement,
});

/** The team's maps, live: Office keeps them in the page's state. */
export function useMaps(app: OfficeApp, w: Words, say: Say) {
  const { locale } = app.context;
  const state = shallowRef(sorted(app.elements, locale));
  const canUndo = ref(app.canUndo);
  const canRedo = ref(app.canRedo);
  const busy = ref(false);
  const read = () => {
    state.value = sorted(app.elements, locale);
    canUndo.value = app.canUndo;
    canRedo.value = app.canRedo;
  };
  /** Who else last changed each theme. */
  const changedBy = new Map<string, string>();
  const stop = app.onChange((_, batch) => {
    for (const { id } of batch?.ops ?? [])
      if (app.elements[id]?.type === "theme")
        changedBy.set(
          id,
          app.people.find((p) => p.userId === batch!.userId)?.name ?? "",
        );
    read();
  });

  const maps = computed(() => state.value.maps);
  const mapOf = (id: string) => maps.value.find((m) => m.id === id);
  /** An id of ours stays ours, whatever an agent puts there. */
  const themes = computed(() =>
    state.value.themes.filter((t) => !builtIn(t.id)),
  );
  const usedBy = (theme: string) =>
    maps.value.filter((m) => m.theme === theme).length;
  const of = (id: string) => state.value.of.get(id) ?? NONE;

  const largest = () =>
    [...maps.value].sort((a, b) => sizeOf(b.id) - sizeOf(a.id))[0]?.name ?? "";
  const sizeOf = (id: string) => of(id).things.length + of(id).arrows.length;
  /** What a map holds, in words. */
  const holds = (id: string) => {
    const { things } = of(id);
    const groups = things.filter((t) => t.type === "group").length;
    return w.holds(groups, things.length - groups);
  };
  /** The other maps that show this one, and by which thing. */
  const shownOn = (id: string) =>
    maps.value.flatMap((map) => {
      const by = of(map.id).things.find(
        (t) => t.type === "submap" && t.ref === id,
      );
      return by && map.id !== id ? [{ map, at: by.id }] : [];
    });
  /** How much of what one page of Office holds is used, from 0 to 1. */
  const used = computed(() => {
    void state.value;
    return Math.max(
      Object.keys(app.elements).length / LIMIT.elements,
      bytes(app.elements) / LIMIT.bytes,
    );
  });

  /** Why ops would pass a limit, the first one met; empty when they do not. */
  function refusal(ops: AppOp[]): string {
    const after = { ...app.elements };
    for (const op of ops)
      if (op.op === "put") after[op.id] = op.element;
      else if (op.op === "del") delete after[op.id];
      else if (op.op === "patch" && after[op.id])
        after[op.id] = { ...after[op.id]!, ...op.fields } as AppElement;
    const now = Object.values(after);
    const before = Object.values(app.elements);
    const grows = (is: (e: AppElement) => boolean, limit: number) => {
      const n = now.filter(is).length;
      return n > limit && n > before.filter(is).length ? n : 0;
    };
    for (const op of ops) {
      const el = op.op === "del" ? undefined : after[op.id];
      if (!el) continue;
      if (el.type === "note" && chars(el.text as string) > LIMIT.note)
        return w.tooMany.note(chars(el.text as string));
      const name = el.name ?? el.title ?? el.label;
      if (typeof name === "string" && chars(name) > LIMIT.name)
        return w.tooMany.name(chars(name));
      const steps = el.type === "story" ? (el.steps as string[]).length : 0;
      if (steps > LIMIT.steps) return w.tooMany.steps(steps);
    }
    if (grows((e) => e.type === "map", LIMIT.maps)) return w.tooMany.maps;
    if (grows((e) => e.type === "theme", LIMIT.themes)) return w.tooMany.themes;
    const touched = new Set(
      ops.flatMap((op) => (op.op === "put" ? [op.element.map] : [])),
    );
    for (const map of touched) {
      const things = grows(
        (e) => e.map === map && e.type !== "arrow" && e.type !== "story",
        LIMIT.things,
      );
      if (things) return w.tooMany.things(things);
      const arrows = grows(
        (e) => e.map === map && e.type === "arrow",
        LIMIT.arrows,
      );
      if (arrows) return w.tooMany.arrows(arrows);
      if (grows((e) => e.map === map && e.type === "story", LIMIT.stories))
        return w.tooMany.stories;
    }
    const all = grows(() => true, LIMIT.elements);
    if (all) return w.tooMany.elements(all, largest());
    const size = bytes(after);
    if (size > LIMIT.bytes && size > bytes(app.elements))
      return w.tooMany.bytes(largest());
    return "";
  }

  const sent: number[] = [];
  /** Office takes so many posts in a while: a long change waits for its turn. */
  const free = () => {
    const now = Date.now();
    while (sent.length && now - sent[0]! > POST_WINDOW) sent.shift();
    return sent.length < POSTS;
  };
  /** All at once, so that what moves together is seen to. In order when a
   * part must not be there before the rest. */
  async function send(ops: AppOp[], inOrder = false): Promise<boolean> {
    try {
      const posts: Promise<unknown>[] = [];
      for (let i = 0; i < ops.length; i += OPS) {
        while (!free())
          await new Promise((go) =>
            setTimeout(go, POST_WINDOW - (Date.now() - sent[0]!) + 50),
          );
        sent.push(Date.now());
        const post = app.apply(ops.slice(i, i + OPS));
        if (inOrder) await post;
        else posts.push(post);
      }
      await Promise.all(posts);
      return true;
    } catch (e) {
      return failed(e);
    }
  }
  const failed = (e: unknown) => {
    say((e as Error).message || w.failed);
    return false;
  };

  /** The arrows of a map that lost an end to somebody else's change. */
  const loose = (map: string): AppOp[] => {
    const { things, arrows } = of(map);
    const there = new Set(things.map((t) => t.id));
    return arrows
      .filter((a) => !there.has(a.from) || !there.has(a.to))
      .map((a) => ({ op: "del", id: a.id }));
  };

  /** Makes a change of the person's own, which Undo takes back. */
  async function change(ops: AppOp[]): Promise<boolean> {
    if (!ops.length) return true;
    const why = refusal(ops);
    if (why) {
      say(why);
      return false;
    }
    const map = ops
      .map((op) =>
        op.op === "put" ? op.element.map : app.elements[op.id]?.map,
      )
      .find(Boolean) as string | undefined;
    const known = new Set(ops.map((op) => op.id));
    const tidy = map ? loose(map).filter((op) => !known.has(op.id)) : [];
    const done = app.change(ops).then(() => true, failed);
    if (tidy.length) void send(tidy);
    return done;
  }

  /** Undo and Redo leave what somebody changed since. */
  const undo = () => app.undo().catch(failed);
  const redo = () => app.redo().catch(failed);

  const nextOrder = () => Math.max(0, ...maps.value.map((m) => m.order)) + 1;

  const newMap = (name: string): MapEl => ({
    id: newId("map"),
    type: "map",
    name: name.trim(),
    order: nextOrder(),
  });
  /** Answers its id, or why it was not made. */
  async function make(name: string): Promise<{ id?: string; why?: string }> {
    const map = newMap(name);
    const why = refusal([put(map)]);
    if (why) return { why };
    return (await send([put(map)])) ? { id: map.id } : { why: w.failed };
  }

  /** A whole map at once. The map itself comes last: until then nobody sees
   * it, and what a cut line leaves behind is swept later. */
  async function bring(
    name: string,
    things: Draft<Thing>[],
    arrows: Draft<ArrowEl>[],
  ): Promise<{ id?: string; why?: string }> {
    const map = newId("map");
    const ids = new Map(things.map((t) => [t.key, newId(t.type)]));
    const ops = [
      ...things.map(({ key, ...t }) =>
        put({ ...t, map, id: ids.get(key)! } as Thing),
      ),
      ...arrows.map(({ key: _, ...a }) =>
        put({
          ...a,
          map,
          id: newId("arrow"),
          from: ids.get(a.from)!,
          to: ids.get(a.to)!,
        } as ArrowEl),
      ),
      put({ id: map, type: "map", name, order: nextOrder() }),
    ];
    const why = refusal(ops);
    if (why) return { why };
    busy.value = true;
    const done = await send(ops, true);
    if (!done)
      await send(
        ops.flatMap((op): AppOp[] =>
          app.elements[op.id] ? [{ op: "del", id: op.id }] : [],
        ),
      );
    busy.value = false;
    return done ? { id: map } : { why: w.failed };
  }

  /** Where the next new page of a map starts. */
  const remember = (map: MapEl, notebook: string, parent: string) =>
    (map.notebook ?? "") !== notebook || (map.parent ?? "") !== parent
      ? send([{ op: "patch", id: map.id, fields: { notebook, parent } }])
      : Promise.resolve(true);

  const rename = (map: MapEl, name: string) =>
    send([{ op: "patch", id: map.id, fields: { name: name.trim() } }]);

  async function remove(map: MapEl) {
    const { things, arrows, stories } = of(map.id);
    if (!(await send([{ op: "del", id: map.id }]))) return false;
    say(w.removed(map.name));
    void send(
      [...stories, ...arrows, ...things].map(({ id }) => ({ op: "del", id })),
    );
    return true;
  }

  /** What an import or a deletion that was cut short left, a day after. */
  function sweep(now = Date.now()) {
    if (!app.canEdit) return;
    const there = new Set(maps.value.map((m) => m.id));
    const lost = [...state.value.of]
      .filter(([map]) => !there.has(map) && now - timeOf(map) > DAY)
      .flatMap(([, { things, arrows, stories }]) => [
        ...stories,
        ...arrows,
        ...things,
      ])
      .slice(0, OPS * 5);
    if (lost.length) void send(lost.map(({ id }) => ({ op: "del", id })));
  }

  return {
    maps,
    mapOf,
    themes,
    usedBy,
    changedBy: (id: string) => changedBy.get(id) ?? "",
    of,
    used,
    sizeOf,
    holds,
    shownOn,
    newMap,
    refusal,
    change,
    undo,
    redo,
    forget: () => app.forget(),
    canUndo,
    canRedo,
    make,
    bring,
    rename,
    remember,
    remove,
    sweep,
    busy,
    stop,
  };
}
export type Maps = ReturnType<typeof useMaps>;
