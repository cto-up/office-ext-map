/** The blocks that Office fills in as it shows a page: cards, a chart, an app. */
export const SHOWN_IN_OFFICE = new Set([
  "tasks",
  "chart",
  "objects",
  "app",
  "mermaid",
]);

const ENTITIES: Record<string, string> = {
  amp: "&",
  lt: "<",
  gt: ">",
  quot: '"',
  apos: "'",
  nbsp: "\u00a0",
};
/** Text as it reads: Markdown may write a letter as an entity. */
export const plain = (text: string) =>
  text.replace(/&(?:#(\d{1,7})|(\w{2,4}));/g, (all, code, name) =>
    code
      ? Number(code) > 0 && Number(code) <= 0x10ffff
        ? String.fromCodePoint(Number(code))
        : all
      : (ENTITIES[name] ?? all),
  );

/** Where a link of a page goes: another page, or an address that Office opens.
 * Any other is only its text. */
export function linkOf(
  href: string,
): { page: string } | { url: string } | null {
  const page = /^\/kb\/p\/([0-9a-f-]{36})$/i.exec(href)?.[1];
  if (page) return { page: page.toLowerCase() };
  return /^(https?:\/\/|mailto:)/i.test(href) ? { url: href } : null;
}
