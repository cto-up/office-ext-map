import {
  type AppBoard,
  type AppCard,
  type AppPageRef,
  type AppPageText,
  type OfficeApp,
} from "office-ext-sdk";
import { textWords } from "office-ext-sdk/text";
import { computed, ref, shallowRef } from "vue";
import type { Words } from "./i18n";
import type { NoteEl, RefEl, SubmapEl, Thing } from "./model";
import { cut, isShown } from "./model";

export type Page = Extract<AppPageRef, { title: string }>;

/** The day a card is due, in few letters. */
export const dayOf = (card: AppCard, locale: string) =>
  card.dueOn
    ? new Intl.DateTimeFormat(locale, {
        month: "short",
        day: "numeric",
        timeZone: "UTC",
      }).format(new Date(`${card.dueOn}T00:00:00Z`))
    : "";

/** The lines of a note, without its signs. */
export const linesOf = (text: string) =>
  textWords(text)
    .split("\n")
    .map((line) => line.trim())
    .filter(Boolean);

/** What a thing is, with its icon: "Note, risk". */
export const kindOf = (t: Thing, w: Words) =>
  "icon" in t && t.icon
    ? `${w.kinds[t.type]}, ${w.icons[t.icon].toLowerCase()}`
    : w.kinds[t.type];

/** How many texts are kept, so that going back shows one at once. */
const MAX_TEXTS = 20;

/** What one call of app.pages takes. */
const MAX_PAGES_ASKED = 200;

/** What Office says of the pages and cards of a map, read when it is looked
 * at and never kept in it. `mapName` is that of another map, if it is there. */
export function useFacts(
  app: OfficeApp,
  w: Words,
  mapName: (id: string) => string | undefined,
) {
  const pages = shallowRef(new Map<string, AppPageRef>());
  const board = shallowRef<AppBoard | null>(null);
  const cards = shallowRef(new Map<string, AppCard>());
  /** Null for a text that could not be read. */
  const texts = shallowRef(new Map<string, AppPageText | null>());
  let openText = "";
  const failed = ref("");
  const asked = new Set<string>();

  const stopCards = app.onCards((changed) => {
    const next = new Map(cards.value);
    for (const c of changed)
      if ("deleted" in c) next.delete(c.id);
      else next.set(c.id, c);
    cards.value = next;
  });

  async function readBoard() {
    const b = await app.board();
    board.value = b;
    cards.value = new Map(b.cards.map((c) => [c.id, c]));
  }
  function keep(list: AppPageRef[]) {
    const next = new Map(pages.value);
    for (const p of list) next.set(p.id, p);
    pages.value = next;
  }
  async function readPages(ids: string[]) {
    for (const id of ids) asked.add(id);
    try {
      for (let i = 0; i < ids.length; i += MAX_PAGES_ASKED)
        keep(await app.pages(ids.slice(i, i + MAX_PAGES_ASKED)));
    } catch (e) {
      for (const id of ids) asked.delete(id);
      throw e;
    }
  }
  /** Reads the text of the page that is open, or none. */
  async function readText(id: string) {
    openText = id;
    if (!id) return;
    const text = await app.pageText(id).catch(() => null);
    const next = new Map(texts.value);
    next.delete(id);
    next.set(id, text);
    for (const old of [...next.keys()].slice(0, -MAX_TEXTS)) next.delete(old);
    texts.value = next;
  }
  const idsOf = (things: Thing[]) => [
    ...new Set(things.flatMap((t) => (t.type === "page" ? [t.ref] : []))),
  ];
  async function tried(run: () => Promise<unknown>) {
    try {
      await run();
      failed.value = "";
    } catch (e) {
      failed.value = (e as Error).message || w.notRead;
    }
  }
  /** Reads what is not known yet. */
  const learn = (things: Thing[]) =>
    tried(async () => {
      const ids = idsOf(things).filter((id) => !asked.has(id));
      await Promise.all([
        ids.length ? readPages(ids) : null,
        board.value || !things.some((t) => t.type === "card")
          ? null
          : readBoard(),
      ]);
    });
  /** Reads all of it again. */
  const refresh = (things: Thing[]) =>
    tried(() =>
      Promise.all([readPages(idsOf(things)), readBoard(), readText(openText)]),
    );

  /** One page, and the text that is open. */
  const readAgain = (id: string) =>
    tried(() => Promise.all([readPages([id]), readText(openText)]));

  const pageOf = (id: string): Page | null | undefined => {
    const p = pages.value.get(id);
    return p && (p.hidden ? null : p);
  };
  const cardOf = (id: string): AppCard | null | undefined =>
    cards.value.get(id) ?? (board.value ? null : undefined);
  /** Null for one the team cannot open; undefined while it is read. */
  const titleOf = (t: RefEl | SubmapEl) => {
    if (t.type === "submap") return mapName(t.ref) ?? null;
    const known = t.type === "page" ? pageOf(t.ref) : cardOf(t.ref);
    return known === null ? null : known?.title;
  };
  /** Nobody in the team can open it any more. */
  const shut = (t: Thing) => isShown(t) && titleOf(t) === null;
  const read = new Map<string, { text: string; first: string }>();
  function firstWords({ id, text }: NoteEl): string {
    let known = read.get(id);
    if (known?.text !== text) {
      read.set(id, (known = { text, first: linesOf(text)[0] ?? "" }));
    }
    return known!.first;
  }
  /** What a thing is called in a sentence. */
  const nameOf = (t: Thing | undefined): string => {
    if (!t) return "";
    if (t.type === "note")
      return cut(
        firstWords(t) || t.imageAlt || (t.image ? w.image : w.note),
        60,
      );
    if (t.type === "group") return t.title || w.group;
    const title = titleOf(t);
    if (title === null) return w.locked[t.type];
    return title ?? w.waiting;
  };
  const columns = computed(
    () => new Map(board.value?.columns.map((c) => [c.id, c.name])),
  );
  const columnOf = (c: AppCard) => columns.value.get(c.columnId) ?? "";

  return {
    pages,
    cards,
    board,
    failed,
    keep,
    readBoard,
    texts,
    readText,
    learn,
    refresh,
    readAgain,
    pageOf,
    cardOf,
    titleOf,
    shut,
    nameOf,
    columnOf,
    stop: stopCards,
  };
}
export type Facts = ReturnType<typeof useFacts>;
