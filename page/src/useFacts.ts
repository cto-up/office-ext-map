import {
  type AppBoard,
  type AppCard,
  type AppPageRef,
  type OfficeApp,
} from "office-ext-sdk";
import { computed, ref, shallowRef } from "vue";
import type { Words } from "./i18n";
import type { RefEl, Thing } from "./model";
import { cut } from "./model";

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

/** What one call of app.pages takes. */
const MAX_PAGES_ASKED = 200;

/** What Office says of the pages and cards of a map, read when it is looked
 * at and never kept in it. */
export function useFacts(app: OfficeApp, w: Words) {
  const pages = shallowRef(new Map<string, AppPageRef>());
  const board = shallowRef<AppBoard | null>(null);
  const cards = shallowRef(new Map<string, AppCard>());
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
    tried(() => Promise.all([readPages(idsOf(things)), readBoard()]));

  const pageOf = (id: string): Page | null | undefined => {
    const p = pages.value.get(id);
    return p && (p.hidden ? null : p);
  };
  const cardOf = (id: string): AppCard | null | undefined =>
    cards.value.get(id) ?? (board.value ? null : undefined);
  /** Null for one the team cannot open; undefined while it is read. */
  const titleOf = (t: RefEl) =>
    (t.type === "page" ? pageOf(t.ref) : cardOf(t.ref))?.title ??
    ((t.type === "page" ? pageOf(t.ref) : cardOf(t.ref)) === null
      ? null
      : undefined);
  /** What a thing is called in a sentence. */
  const nameOf = (t: Thing | undefined): string => {
    if (!t) return "";
    if (t.type === "note")
      return cut(t.text.split("\n")[0]!.trim() || w.note, 60);
    if (t.type === "group") return t.title || w.group;
    const title = titleOf(t);
    if (title === null) return t.type === "page" ? w.lockedPage : w.lockedCard;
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
    learn,
    refresh,
    pageOf,
    cardOf,
    titleOf,
    nameOf,
    columnOf,
    stop: stopCards,
  };
}
export type Facts = ReturnType<typeof useFacts>;
