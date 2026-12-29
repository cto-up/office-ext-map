/** How a note looks once open or presented: what each layout makes of its
 * Markdown. No word is ever left out. */
import { textHtml, textWords, type TextToken } from "office-ext-sdk/text";
import { chars, type NoteEl } from "./model";
import { MIN_WORDS } from "./fit";
import type { WordSize } from "./themes";

export const LAYOUTS = [
  "title",
  "statement",
  "number",
  "quote",
  "columns",
  "image",
] as const;
export type Layout = (typeof LAYOUTS)[number];

/** A piece of the Markdown, and how many boxes to tick come before it. */
export interface Part {
  text: string;
  boxes: number;
}
export interface Parts {
  lead?: Part;
  rest?: Part;
  columns?: [Part, Part];
  /** What the layout has no place for. */
  under?: Part;
  /** From 0 to 100, for a number that says so. */
  share?: number;
}
export type Need = "words" | "number" | "headings" | "image";

/** With its sign and its unit. */
export const MAX_NUMBER = 12;
const NUMBER =
  /^[^\p{L}\p{N}]{0,3}\p{L}{0,3}[^\p{L}\p{N}]{0,3}\p{N}[\p{N}\s.,'’:/]*[^\p{N}]{0,9}$/u;
const SHARE = /^[~≈<>≤≥]?\s?(\d{1,3}(?:[.,]\d+)?)\s?%$/;

type Sizes = Record<Layout | "", { words: number; lead: [number, number] }>;
/** The sizes of the words on a screen 1280 pixels wide: the largest, and of
 * the lead, which the eye goes to, the smallest and the largest. */
const sizes = (
  words: [number, number, number, number, number, number, number],
  lead: [number, number, number, number, number, number],
): Sizes => ({
  "": { words: words[0], lead: [MIN_WORDS, MIN_WORDS] },
  title: { words: words[1], lead: [32, lead[0]] },
  statement: { words: words[2], lead: [MIN_WORDS, lead[1]] },
  number: { words: words[3], lead: [32, lead[2]] },
  quote: { words: words[4], lead: [MIN_WORDS, lead[3]] },
  columns: { words: words[5], lead: [32, lead[4]] },
  image: { words: words[6], lead: [32, lead[5]] },
});
export const SIZES: Record<WordSize, Sizes> = {
  normal: sizes([96, 36, 30, 44, 30, 38, 34], [88, 92, 360, 72, 84, 80]),
  large: sizes([108, 38, 30, 46, 30, 40, 36], [104, 112, 380, 78, 88, 92]),
  huge: sizes([132, 44, 38, 60, 38, 54, 48], [196, 164, 540, 118, 168, 136]),
};

/** The largest pieces of a text, by the lines they are on. */
function blocksOf(text: string) {
  const blocks: { kind: string; from: number; to: number; first: number }[] =
    [];
  /** How many lines the first one of a paragraph is, as far as it can be cut
   * off: not in the middle of what is bold. */
  const firstLine = ({ map, children }: TextToken) => {
    let deep = 0;
    for (const t of children ?? []) {
      deep += t.nesting;
      if (t.type === "softbreak" || t.type === "hardbreak")
        return deep ? map![1] - map![0] : 1;
    }
    return map![1] - map![0];
  };
  textHtml(text, {
    change(tokens) {
      let deep = 0;
      tokens.forEach((t, i) => {
        if (!deep && t.nesting >= 0 && t.map) {
          const [from, to] = t.map;
          const line = t.type === "paragraph_open" && firstLine(tokens[i + 1]!);
          blocks.push({
            kind: t.type.replace(/_open$/, ""),
            from,
            to,
            first: line || to - from,
          });
        }
        deep += t.nesting;
      });
    },
  });
  return blocks;
}
const boxesIn = (text: string) =>
  textHtml(text, { boxes: "read" }).split(" data-box=").length - 1;

/** What a layout shows of a note, or what the note misses for it. */
export function partsOf(note: NoteEl, layout: Layout): Parts | { needs: Need } {
  if (layout === "image" && !note.image) return { needs: "image" };
  if (!textWords(note.text).trim())
    return layout === "image" ? {} : { needs: "words" };
  const lines = note.text.split(/\r\n?|\n/);
  const blocks = blocksOf(note.text);
  // The addresses of its links, which are written apart, are for every part.
  const apart = lines
    .filter((l, i) => l.trim() && !blocks.some((b) => i >= b.from && i < b.to))
    .join("\n");
  const part = (from: number, to = lines.length): Part | undefined => {
    const text = lines.slice(from, to).join("\n");
    return blocks.some((b) => b.from < to && b.to > from)
      ? {
          text: apart ? `${text}\n\n${apart}` : text,
          boxes: boxesIn(lines.slice(0, from).join("\n")),
        }
      : undefined;
  };
  const cut = blocks[0]!.from + blocks[0]!.first;
  const lead = part(0, cut);
  const rest = part(cut);
  if (layout === "statement") return { lead: part(0) };
  if (layout === "number") {
    const words = textWords(lead!.text).trim();
    const said = ["heading", "paragraph"].includes(blocks[0]!.kind);
    if (!said || chars(words) > MAX_NUMBER || !NUMBER.test(words))
      return { needs: "number" };
    const share = parseFloat(SHARE.exec(words)?.[1]?.replace(",", ".") ?? "");
    return { lead, rest, ...(share <= 100 && { share }) };
  }
  if (layout === "quote") {
    const last = blocks.at(-1)!;
    return last.kind === "paragraph" && blocks.length > 1
      ? { lead: part(0, last.from), rest: part(last.from) }
      : { lead: part(0) };
  }
  if (layout === "columns") {
    const heads = blocks.filter((b) => b.kind === "heading");
    const [a, b] = heads;
    const says = (from: number, to?: number) =>
      !!textWords(lines.slice(from, to).join("\n")).trim();
    if (!a || !b || heads.length > 2 || !says(a.to, b.from) || !says(b.to))
      return { needs: "headings" };
    return {
      columns: [part(a.from, b.from)!, part(b.from)!],
      under: part(0, a.from),
    };
  }
  return { lead, rest };
}

/** What a note is shown as. A layout that no longer suits it is kept, for
 * when it does again; until then it is shown as written. */
export function shownAs(note: NoteEl): { layout: Layout | ""; parts: Parts } {
  if (note.layout) {
    const parts = partsOf(note, note.layout);
    if (!("needs" in parts)) return { layout: note.layout, parts };
  }
  return { layout: "", parts: { rest: { text: note.text, boxes: 0 } } };
}
