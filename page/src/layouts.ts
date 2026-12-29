/** How a note looks once open or presented: what each layout makes of its
 * Markdown. No word is ever left out. */
import { textWords } from "office-ext-sdk/text";
import {
  axesOf,
  cellsOf,
  chartOf,
  CHARTS,
  flowOf,
  isNumber,
  listOf,
  LISTS,
  MAX_GAIN,
  missing,
  PICTURES_LIMIT,
  pointsOf,
  TABLE_LIMIT,
  turnsOf,
  whole,
  wordsOf,
  type Chart,
  type ChartData,
  type Flow,
  type ListLayout,
  type Missing,
  type Point,
} from "./figures";
import { MIN_WORDS } from "./fit";
import {
  chars,
  picturesOf,
  type ImageSide,
  type NoteEl,
  type Picture,
} from "./model";
import {
  read,
  type Block,
  type Item,
  type Part,
  type Reading,
} from "./reading";
import type { WordSize } from "./themes";

export const LAYOUTS = [
  "title",
  "statement",
  "number",
  "stats",
  "quote",
  "columns",
  "image",
  "cover",
  "points",
  "gallery",
  "logos",
  "bars",
  "lines",
  "area",
  "donut",
  "funnel",
  "gauge",
  "radar",
  "steps",
  "timeline",
  "cycle",
  "pyramid",
  "iceberg",
  "tree",
  "flow",
  "before",
  "ledger",
  "matrix",
  "decision",
  "table",
  "people",
  "dialogue",
  "callout",
  "term",
] as const;
export type Layout = (typeof LAYOUTS)[number];

export type Figure =
  | { chart: ChartData }
  | { items: Item[]; axes?: [Part, Part] }
  | { points: Point[] }
  /** Of its images, in order. */
  | { captions: Item[] }
  | { flow: Flow }
  | { table: Part };
export interface Parts {
  lead?: Part;
  rest?: Part;
  columns?: [Part, Part];
  figure?: Figure;
  /** What was won, between two columns. */
  gain?: Part;
  /** What the layout has no place for. */
  under?: Part;
  /** From 0 to 100, for a number that says so. */
  share?: number;
}

const SHARE = /^[~≈<>≤≥]?\s?(\d{1,3}(?:[.,]\d+)?)\s?%$/;

interface Size {
  words: number;
  lead: [number, number];
}
type Sizes = Record<Layout | "", Size>;
/** The sizes of the words on a screen 1280 pixels wide: the largest, and of
 * the lead, which the eye goes to, the smallest and the largest. */
const sizes = (
  words: [number, number, number, number, number, number, number],
  lead: [number, number, number, number, number, number],
  /** Of every layout that draws a figure. */
  figure: [number, number],
): Sizes => ({
  ...(Object.fromEntries(
    LAYOUTS.map((l) => [l, { words: figure[0], lead: [28, figure[1]] }]),
  ) as Record<Layout, Size>),
  "": { words: words[0], lead: [MIN_WORDS, MIN_WORDS] },
  title: { words: words[1], lead: [32, lead[0]] },
  statement: { words: words[2], lead: [MIN_WORDS, lead[1]] },
  number: { words: words[3], lead: [32, lead[2]] },
  quote: { words: words[4], lead: [MIN_WORDS, lead[3]] },
  columns: { words: words[5], lead: [32, lead[4]] },
  image: { words: words[6], lead: [32, lead[5]] },
  gauge: { words: words[3], lead: [32, lead[2] / 2] },
  before: { words: words[5], lead: [32, lead[4]] },
  ledger: { words: words[5], lead: [32, lead[4]] },
  cover: { words: words[1], lead: [32, lead[0]] },
  term: { words: words[1], lead: [32, lead[0]] },
  callout: { words: words[1], lead: [32, lead[4]] },
});
export const SIZES: Record<WordSize, Sizes> = {
  normal: sizes(
    [96, 36, 30, 44, 30, 38, 34],
    [88, 92, 360, 72, 84, 80],
    [34, 60],
  ),
  large: sizes(
    [108, 38, 30, 46, 30, 40, 36],
    [104, 112, 380, 78, 88, 92],
    [36, 66],
  ),
  huge: sizes(
    [132, 44, 38, 60, 38, 54, 48],
    [196, 164, 540, 118, 168, 136],
    [46, 104],
  ),
};

/** What a figure is made of, where it starts and where it ends. */
type Found = { figure: Figure; from: number; to: number } | Missing;
const isOne = <T extends string>(all: readonly T[], one: string): one is T =>
  (all as readonly string[]).includes(one);

const GALLERIES = ["gallery", "logos"] as const;
/** Whether the images of the note are all that it shows. */
export const isGallery = (
  layout: Layout | "",
): layout is (typeof GALLERIES)[number] => isOne(GALLERIES, layout);
const spanOf = ({ from, to }: Block) => ({ from, to });

function figureIn(r: Reading, layout: Layout, images: number): Found {
  const at = ({ from, to }: Block, figure: Figure): Found => ({
    ...{ figure, from, to },
  });
  if (layout === "dialogue") {
    const turns = turnsOf(r);
    if ("needs" in turns) return turns;
    return { figure: { items: turns.items }, from: turns.from, to: turns.to };
  }
  if (layout === "table" || isOne<Chart>(CHARTS, layout)) {
    const table = r.blocks.find((b) => b.kind === "table");
    if (!table) return missing(layout === "table" ? "table" : "figures");
    const rows = cellsOf(table);
    if (layout !== "table") {
      const chart = chartOf(rows, layout);
      return "needs" in chart ? chart : at(table, { chart });
    }
    const [n, columns] = [rows.length - 1, rows[0]!.length];
    if (n > TABLE_LIMIT.rows) return missing("rows", n, TABLE_LIMIT.rows);
    if (columns > TABLE_LIMIT.columns)
      return missing("columns", columns, TABLE_LIMIT.columns);
    return at(table, { table: r.part(table.from, table.to)! });
  }
  const list = r.blocks.find((b) => /_list$/.test(b.kind));
  const items = list ? r.items(list) : [];
  if (isGallery(layout)) {
    if (items.length > images) return missing("captions", items.length, images);
    const end = { from: r.lines.length, to: r.lines.length };
    const captions = items.map(whole);
    return { figure: { captions }, ...(list ? spanOf(list) : end) };
  }
  if (layout === "flow") {
    const flow = list ? flowOf(items) : missing("arrows");
    return "needs" in flow ? flow : at(list!, { flow });
  }
  const found = listOf(items, layout as ListLayout);
  if ("needs" in found) return found;
  if (layout === "matrix") {
    const above = r.blocks[r.blocks.indexOf(list!) - 1];
    const axes = axesOf(r, above);
    if (axes)
      return {
        figure: { ...found, axes },
        ...{ from: above!.from, to: list!.to },
      };
  }
  return at(
    list!,
    layout === "points" ? { points: pointsOf(r, found.items) } : found,
  );
}
/** The first line of what is above the figure is large. */
function withFigure(
  r: Reading,
  layout: Layout,
  images: number,
): Parts | Missing {
  const found = figureIn(r, layout, images);
  if ("needs" in found) return found;
  const { figure, from, to } = found;
  const first = r.blocks[0]!;
  const cut = Math.min(from, first.from + first.first);
  return {
    figure,
    lead: r.part(0, cut),
    rest: r.part(cut, from),
    under: r.part(to),
  };
}
const FIGURES = [
  ...[...CHARTS, ...LISTS, ...GALLERIES],
  ...(["table", "dialogue", "flow"] as const),
];
/** Whether it draws a table, a list or lines of the note. */
export const hasFigure = (layout: Layout | "") => isOne(FIGURES, layout);
const PICTURED = ["image", "cover", "points"] as const;

/** What a layout shows of a note, or what the note misses for it. */
export function partsOf(note: NoteEl, layout: Layout): Parts | Missing {
  const pictured = isOne(PICTURED, layout);
  if (pictured && !note.image) return missing("image");
  const images = picturesOf(note).length;
  if (isGallery(layout)) {
    const [min, max] = PICTURES_LIMIT[layout];
    if (images < min) return missing("images", images, min);
    if (images > max) return missing("manyImages", images, max);
    if (!textWords(note.text).trim()) return { figure: { captions: [] } };
  }
  if (!textWords(note.text).trim())
    return pictured && layout !== "points" ? {} : missing("words");
  const r = read(note.text);
  const { blocks, part } = r;
  if (hasFigure(layout)) return withFigure(r, layout, images);
  const cut = blocks[0]!.from + blocks[0]!.first;
  const lead = part(0, cut);
  const rest = part(cut);
  if (layout === "statement") return { lead: part(0) };
  if (layout === "term") return rest ? { lead, rest } : missing("meaning");
  if (layout === "number" || layout === "gauge") {
    const words = textWords(lead!.text).trim();
    const said = ["heading", "paragraph"].includes(blocks[0]!.kind);
    const is = said && isNumber(words);
    const share = parseFloat(SHARE.exec(words)?.[1]?.replace(",", ".") ?? "");
    if (layout === "gauge" && !(is && share <= 100)) return missing("percent");
    if (!is) return missing("number");
    return { lead, rest, ...(share <= 100 && { share }) };
  }
  if (layout === "quote") {
    const last = blocks.at(-1)!;
    return last.kind === "paragraph" && blocks.length > 1
      ? { lead: part(0, last.from), rest: part(last.from) }
      : { lead: part(0) };
  }
  if (layout === "columns" || layout === "before" || layout === "ledger") {
    const heads = blocks.filter((b) => b.kind === "heading");
    const [a, b] = heads;
    if (!a || !b || heads.length > 2 || !r.says(a.to, b.from) || !r.says(b.to))
      return missing("headings");
    const columns: [Part, Part] = [part(a.from, b.from)!, part(b.from)!];
    const above = part(0, a.from);
    if (layout !== "before") return { columns, under: above };
    const n = chars(textWords(above?.text ?? "").trim());
    return n > MAX_GAIN
      ? missing("gain", n, MAX_GAIN)
      : {
          columns,
          gain: above && { ...above, text: above.text.replace(/-+>/g, "→") },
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

/** The side of the slide its image has for itself, if any: a cover has it
 * everywhere, and with no words there is nothing beside it. */
export const sideOf = (note: NoteEl): ImageSide | "" =>
  note.image && note.text.trim() && !hasNoSide(shownAs(note).layout)
    ? (note.imageAt ?? "")
    : "";
export const hasNoSide = (layout: Layout | "") =>
  layout === "cover" || isGallery(layout);
/** Whether some of the image can be cut off, so that how it is matters. */
export const isFramed = (note: NoteEl) =>
  !!sideOf(note) ||
  (!textWords(note.text).trim() && shownAs(note).layout !== "logos") ||
  ["cover", "image", "gallery"].includes(shownAs(note).layout) ||
  (shownAs(note).layout === "title" && !note.icon);
/** Whether there is anything to say of how its first image is. */
export const canArrange = (note: NoteEl) =>
  !!note.image && shownAs(note).layout !== "logos";

const plain = (name: string) =>
  name.normalize("NFD").replace(/\p{M}/gu, "").trim().toLowerCase();
/** The photo of each of these people: the one that is described by their
 * name, or else the next in order. */
export function facesOf(names: string[], pictures: Picture[]) {
  const left = [...pictures];
  const take = (at: number) => (at < 0 ? undefined : left.splice(at, 1)[0]);
  const named = names.map((name) =>
    take(left.findIndex((p) => plain(p.alt) === plain(name))),
  );
  const faces = named.map((face) => face ?? left.shift());
  return { faces, left };
}
/** The images of a note as its layout shows them. */
export function picturesIn(note: NoteEl): {
  /** Of each person. */
  faces: (Picture | undefined)[];
  /** What the layout has no place for. */
  others: Picture[];
} {
  const all = picturesOf(note);
  const { layout, parts } = shownAs(note);
  if (isGallery(layout)) return { faces: [], others: [] };
  if (layout !== "people" || !parts.figure || !("items" in parts.figure))
    return { faces: [], others: all.slice(1) };
  const names = parts.figure.items.map((i) => wordsOf(i.head));
  const { faces, left } = facesOf(names, sideOf(note) ? all.slice(1) : all);
  return { faces, others: left };
}
