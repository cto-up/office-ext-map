/** The blocks that Office fills in as it shows a page: cards, a chart, an app. */
export const SHOWN_IN_OFFICE = new Set([
  "tasks",
  "chart",
  "objects",
  "app",
  "mermaid",
]);

/** Where a link of a page goes: another page, or an address that Office opens.
 * Any other is only its text. */
export function linkOf(
  href: string,
): { page: string } | { url: string } | null {
  const page = /^\/kb\/p\/([0-9a-f-]{36})$/i.exec(href)?.[1];
  if (page) return { page: page.toLowerCase() };
  return /^(https?:\/\/|mailto:)/i.test(href) ? { url: href } : null;
}
