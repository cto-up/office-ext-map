/** The pieces of a note's Markdown, as its layouts take them. */
import { textHtml, textWords, type TextToken } from "office-ext-sdk/text";

/** A piece of the Markdown, and how many boxes to tick come before it. */
export interface Part {
  text: string;
  boxes: number;
}
/** One of the largest pieces, by the lines it is on. */
export interface Block {
  kind: string;
  from: number;
  to: number;
  /** How many lines the first one of a paragraph is, as far as it can be cut
   * off: not in the middle of what is bold. */
  first: number;
  tokens: TextToken[];
}
/** An entry of a list. */
export interface Item {
  /** What is before the first colon, or all of it. */
  head: Part;
  rest?: Part;
  items: Item[];
  /** Those of the list in it, as they are written. */
  inside?: Part;
  /** The line it starts on, and what it says. */
  line: number;
  own: string;
}
export interface Reading {
  lines: string[];
  blocks: Block[];
  part: (from: number, to?: number) => Part | undefined;
  /** Whether there are words on these lines. */
  says: (from: number, to?: number) => boolean;
  items: (list: Block) => Item[];
  /** A text that is no longer on its own lines. */
  piece: (text: string, boxes?: number) => Part;
}

const boxesIn = (text: string) =>
  textHtml(text, { boxes: "read" }).split(" data-box=").length - 1;
const MARK = /^\s*(?:[-*+]|\d{1,9}[.)])\s+/;
export const BOX = /^\[[ xX]\]\s+/;

function firstLine({ map, children }: TextToken) {
  let deep = 0;
  for (const t of children ?? []) {
    deep += t.nesting;
    if (t.type === "softbreak" || t.type === "hardbreak")
      return deep ? map![1] - map![0] : 1;
  }
  return map![1] - map![0];
}
function blocksOf(text: string) {
  const blocks: Block[] = [];
  textHtml(text, {
    change(tokens) {
      let deep = 0;
      tokens.forEach((t, i) => {
        if (!deep && t.nesting >= 0 && t.map) {
          const [from, to] = t.map;
          const line = t.type === "paragraph_open" && firstLine(tokens[i + 1]!);
          const kind = t.type.replace(/_open$/, "");
          blocks.push({ kind, from, to, first: line || to - from, tokens: [] });
        }
        blocks.at(-1)?.tokens.push(t);
        deep += t.nesting;
      });
    },
  });
  return blocks;
}

const COLON = /\s*[:：](\*\*|__|\*|_)?(?=\s|$)/g;
const said = (md: string) => textWords(md).replace(/[\s:：]/g, "");
/** A line cut at its first colon, unless that is in a link or in what is
 * bold: both halves then still say the same. */
export function atColon(line: string): [string, string] | null {
  for (const m of line.matchAll(COLON)) {
    const head = line.slice(0, m.index) + (m[1] ?? "");
    const rest = line.slice(m.index + m[0].length).trim();
    if (said(head) && said(head) + said(rest) === said(line))
      return [head, rest];
  }
  return null;
}

export function read(text: string): Reading {
  const lines = text.split(/\r\n?|\n/);
  const blocks = blocksOf(text);
  // The addresses of its links, which are written apart, are for every part.
  const apart = lines
    .filter((l, i) => l.trim() && !blocks.some((b) => i >= b.from && i < b.to))
    .join("\n");
  const piece = (text: string, boxes = 0): Part => ({
    text: apart ? `${text}\n\n${apart}` : text,
    boxes,
  });
  const before = (line: number) => boxesIn(lines.slice(0, line).join("\n"));
  const itemOf = (from: number, end: number, to: number, items: Item[]) => {
    const [start, ...more] = lines.slice(from, end) as [string, ...string[]];
    const mark = MARK.exec(start)?.[0] ?? "";
    // "- 1. Network" is a list in a list for Markdown: here, words.
    const own = start
      .slice(mark.length)
      .replace(/^(\d{1,9})([.)])(?=\s)/, "$1\\$2");
    // Without its bullet, which only a box needs.
    const bullet = BOX.test(own) ? "- " : "";
    const cut = atColon(own);
    const nearer = (l: string) => {
      const blank = l.length - l.trimStart().length;
      return l.slice(Math.min(blank, mark.length));
    };
    const under = more.map(nearer);
    const boxes = before(from);
    const inside = lines.slice(end, to).map(nearer).join("\n").trim();
    const item = {
      ...{ items, line: from, own },
      ...(inside && { inside: piece(inside, before(end)) }),
    };
    if (!cut) {
      const all = [own, ...under.map((l) => (bullet && l ? `  ${l}` : l))];
      return { ...item, head: piece(bullet + all.join("\n"), boxes) };
    }
    const rest = [cut[1], ...under].join("\n").trim();
    return {
      ...item,
      head: piece(bullet + cut[0], boxes),
      ...(rest && { rest: piece(rest, boxes + (bullet ? 1 : 0)) }),
    };
  };
  return {
    lines,
    blocks,
    piece,
    part: (from, to = lines.length) =>
      blocks.some((b) => b.from < to && b.to > from)
        ? piece(lines.slice(from, to).join("\n"), before(from))
        : undefined,
    says: (from, to) => !!textWords(lines.slice(from, to).join("\n")).trim(),
    items(list) {
      /** The entries of a list from the token after its first, and where it
       * ends. */
      const { tokens } = list;
      const listAt = (i: number): [Item[], number] => {
        const all: Item[] = [];
        for (; !/_list_close$/.test(tokens[i]!.type); i++) {
          const t = tokens[i]!;
          if (t.type !== "list_item_open") continue;
          const [from, to] = t.map!;
          let end = to;
          const inside: Item[] = [];
          for (i++; tokens[i]!.type !== "list_item_close"; i++) {
            if (!/_list_open$/.test(tokens[i]!.type)) continue;
            const line = tokens[i]!.map![0];
            const [more, at] = listAt(i + 1);
            i = at;
            if (line === from) continue;
            end = Math.min(end, line);
            inside.push(...more);
          }
          all.push(itemOf(from, end, to, inside));
        }
        return [all, i];
      };
      return listAt(1)[0];
    },
  };
}
/** What is said by an entry and by those in it. */
export const countOf = (items: Item[]): number =>
  items.reduce((n, i) => n + 1 + countOf(i.items), 0);
export const levelsOf = (items: Item[]): number =>
  items.length ? 1 + Math.max(...items.map((i) => levelsOf(i.items))) : 0;
