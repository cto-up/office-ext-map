/** The figures that are read in a note: the numbers of a table, the entries of
 * a list, the arrows between names. */
import { textWords } from "office-ext-sdk/text";
import {
  atColon,
  BOX,
  countOf,
  levelsOf,
  type Block,
  type Item,
  type Part,
  type Reading,
} from "./reading";

export const CHARTS = [
  "bars",
  "lines",
  "area",
  "donut",
  "funnel",
  "radar",
] as const;
export type Chart = (typeof CHARTS)[number];
/** How many of each it can hold. */
export const CHART_LIMIT: Record<
  Chart,
  { rows: [number, number]; series: number; signed?: boolean }
> = {
  bars: { rows: [1, 12], series: 3, signed: true },
  lines: { rows: [2, 24], series: 3, signed: true },
  area: { rows: [2, 24], series: 3 },
  donut: { rows: [2, 6], series: 1 },
  funnel: { rows: [2, 8], series: 1 },
  radar: { rows: [3, 8], series: 3 },
};
export const LISTS = [
  "stats",
  "steps",
  "timeline",
  "matrix",
  "cycle",
  "pyramid",
  "iceberg",
  "tree",
  "decision",
  "people",
  "points",
] as const;
export type ListLayout = (typeof LISTS)[number];
export const LIST_LIMIT: Record<ListLayout | "dialogue", [number, number]> = {
  stats: [2, 4],
  steps: [2, 6],
  timeline: [2, 8],
  matrix: [4, 4],
  cycle: [3, 6],
  pyramid: [2, 6],
  iceberg: [2, 6],
  tree: [2, 16],
  decision: [2, 8],
  people: [1, 12],
  points: [1, 8],
  dialogue: [2, 10],
};
/** How many images they show. */
export const PICTURES_LIMIT = { gallery: [2, 6], logos: [2, 12] } as const;
export const TREE_LEVELS = 3;
export const TABLE_LIMIT = { rows: 12, columns: 6 };
export const FLOW_LIMIT = { boxes: 14, arrows: 20 };
export const MAX_GAIN = 40;
/** With its sign and its unit. */
export const MAX_NUMBER = 12;
/** Of a matrix: the entries in one of its boxes, and the name of an axis. */
export const BOX_LIMIT = { entries: 6, axis: 30 };

export interface Series {
  name: string;
  /** Null: nothing was written. */
  values: (number | null)[];
  /** As it was typed. */
  said: string[];
}
export interface ChartData {
  /** What the names are. */
  title: string;
  names: string[];
  series: Series[];
  /** Around the numbers of an axis: "€" 3 " M". */
  unit: { before: string; after: string; scale: number };
}
export interface Flow {
  boxes: string[];
  arrows: { from: number; to: number; label: string }[];
}
export interface Point extends Item {
  /** In percent of the image, from its top left. */
  at: [number, number];
}
/** What is missing, how many there are, and how many there may be. */
export interface Missing {
  needs: Need;
  n?: number;
  max?: number;
}
export type Need =
  | ("words" | "number" | "headings" | "image" | "percent" | "figures")
  | ("units" | "positive" | "rows" | "fewRows" | "series" | "list" | "entries")
  | ("nested" | "levels" | "colons" | "table" | "columns" | "arrows" | "boxes")
  | ("manyArrows" | "speakers" | "turns" | "meaning" | "gain" | "numbers")
  | ("dates" | "four" | "inBox" | "images" | "manyImages" | "captions");
export const missing = (needs: Need, n?: number, max?: number): Missing => ({
  needs,
  ...(n !== undefined && { n }),
  ...(max !== undefined && { max }),
});

// ---- Numbers

const SAID_NUMBER =
  /^[^\p{L}\p{N}]{0,3}\p{L}{0,3}[^\p{L}\p{N}]{0,3}\p{N}[\p{N}\s.,'’:/]*[^\p{N}]{0,9}$/u;
/** Whether these words are one number, short enough to be drawn large. */
export const isNumber = (words: string) =>
  [...words].length <= MAX_NUMBER && SAID_NUMBER.test(words);

const NUMBER =
  /^([^\d+\-−]*)([+\-−]?)\s*([^\d]*?)(\d(?:[\d\s.,'’]*\d)?)([^\d]*)$/u;
const GROUPS = /^\d{1,3}(?:[\s'’]\d{3})+(?:[.,]\d+)?$/;
const SCALES: Record<string, number> = {
  ...{ k: 1e3, K: 1e3, M: 1e6 },
  ...{ Md: 1e9, Mrd: 1e9, bn: 1e9, B: 1e9 },
};
const SCALE = /^(\s*)(Mrd|Md|bn|k|K|M|B)(?=$|\s|[€$£¥]|[A-Z]{3}$)/;

export interface Read {
  value: number;
  scale: number;
  before: string;
  after: string;
  unit: string;
}
/** A number as people type it: "1 200", "1,200", "12,5 %", "€3.2M". */
export function readNumber(words: string): Read | null {
  const m = NUMBER.exec(words.trim());
  if (!m) return null;
  const [, start, sign, more, digits, after] = m as unknown as string[];
  const before = `${start}${more}`;
  if (before!.trim().length > 4 || after!.trim().length > 12) return null;
  if (/[\s'’]/.test(digits!) && !GROUPS.test(digits!)) return null;
  let plain = digits!.replace(/[\s'’]/g, "");
  const [comma, dot] = [plain.lastIndexOf(","), plain.lastIndexOf(".")];
  if (comma >= 0 && dot >= 0)
    plain = plain.replaceAll(comma > dot ? "." : ",", "");
  else if (/^[1-9]\d{0,2}(,\d{3})+$|^\d{1,3}(\.\d{3}){2,}$/.test(plain))
    plain = plain.replace(/[.,]/g, "");
  const number = Number(plain.replace(",", "."));
  if (!Number.isFinite(number)) return null;
  const scale = SCALES[SCALE.exec(after!)?.[2] ?? ""] ?? 1;
  const unit = `${before}${scale > 1 ? after!.replace(SCALE, "") : after}`
    .replace(/[\s~≈<>≤≥]/g, "")
    .toLowerCase()
    .replace(/(.{2})s$/, "$1");
  return {
    value: (sign && sign !== "+" ? -1 : 1) * number * scale,
    ...{ scale, before: before!.replace(/[~≈<>≤≥]\s*/, ""), after: after! },
    unit,
  };
}

/** Round numbers from under the lowest to over the highest, 6 at most. */
export function ticksOf(low: number, high: number): number[] {
  if (low === high) high = low + 1;
  const rough = (high - low) / 4;
  const ten = 10 ** Math.floor(Math.log10(rough));
  const step = [1, 2, 2.5, 5, 10].find((s) => s * ten >= rough * 0.999)! * ten;
  const from = Math.floor(low / step + 1e-9);
  const to = Math.ceil(high / step - 1e-9);
  return Array.from({ length: to - from + 1 }, (_, i) =>
    Number(((from + i) * step).toPrecision(12)),
  );
}

// ---- Tables

export function cellsOf(table: Block): string[][] {
  const rows: string[][] = [];
  table.tokens.forEach((t, i) => {
    if (t.type === "tr_open") rows.push([]);
    if (t.type === "th_open" || t.type === "td_open")
      rows.at(-1)!.push(textWords(table.tokens[i + 1]!.content).trim());
  });
  return rows;
}
export function chartOf(rows: string[][], chart: Chart): ChartData | Missing {
  const [head, ...body] = rows as [string[], ...string[][]];
  const limit = CHART_LIMIT[chart];
  const n = head.length - 1;
  if (n < 1) return missing("figures");
  if (body.length > limit.rows[1])
    return missing("rows", body.length, limit.rows[1]);
  if (body.length < limit.rows[0]) return missing("fewRows", limit.rows[0]);
  const read = body.map((row) =>
    row.slice(1).map((c) => (/^[-–—]?$/.test(c) ? undefined : readNumber(c))),
  );
  const all = read.flat();
  const numbers = all.filter((r): r is Read => !!r);
  if (
    all.includes(null) ||
    !numbers.length ||
    (!limit.signed && numbers.length < all.length)
  )
    return missing("figures");
  if (n > limit.series) return missing("series", n, limit.series);
  if (new Set(numbers.map((r) => r.unit).filter(Boolean)).size > 1)
    return missing("units");
  if (
    !limit.signed &&
    (numbers.some((r) => r.value < 0) || numbers.every((r) => !r.value))
  )
    return missing("positive");
  const most = numbers.reduce((a, b) =>
    Math.abs(b.value) > Math.abs(a.value) || (!a.unit && b.unit) ? b : a,
  );
  return {
    title: head[0]!,
    names: body.map((r) => r[0]!),
    series: head.slice(1).map((name, i) => ({
      name,
      values: read.map((r) => r[i]?.value ?? null),
      said: body.map((r) => r[i + 1]!),
    })),
    unit: { before: most.before, after: most.after, scale: most.scale },
  };
}

// ---- Lists

/** What the first words of an entry say, without the box before them. */
export const wordsOf = (p: Part) => textWords(p.text.replace(/^- /, "")).trim();
/** "Effort / Value", alone above a matrix: along it, then up it. */
export function axesOf(r: Reading, above?: Block): [Part, Part] | undefined {
  if (above?.kind !== "paragraph" || above.to - above.from > 1) return;
  const names = r.lines[above.from]!.split(/\s+\/\s+/);
  const fit = (name: string) => {
    const n = [...textWords(name).trim()].length;
    return n > 0 && n <= BOX_LIMIT.axis;
  };
  if (names.length !== 2 || !names.every(fit)) return;
  const [x, y] = names as [string, string];
  return [r.piece(x.trim()), r.piece(y.trim())];
}

/** An entry with the list that is in it under its words. */
export const whole = ({ inside, ...item }: Item): Item => {
  const { rest } = item;
  if (!inside) return item;
  const text = `${rest?.text}\n\n${inside.text}`;
  return {
    ...item,
    rest: rest ? { text, boxes: rest.boxes } : inside,
    items: [],
  };
};
export function listOf(
  items: Item[],
  layout: ListLayout,
): { items: Item[] } | Missing {
  const [min, max] = LIST_LIMIT[layout];
  const n = layout === "tree" ? countOf(items) : items.length;
  if (layout === "matrix" && n !== min) return missing("four", n, min);
  if (n < min) return missing("list", min);
  if (n > max) return missing("entries", n, max);
  if (layout === "tree") {
    const levels = levelsOf(items);
    if (levels < 2) return missing("nested");
    if (levels > TREE_LEVELS) return missing("levels", levels, TREE_LEVELS);
    return { items };
  }
  if (layout === "matrix") {
    const most = Math.max(...items.map((i) => countOf(i.items)));
    if (most > BOX_LIMIT.entries)
      return missing("inBox", most, BOX_LIMIT.entries);
  }
  const all = items.map(whole);
  if (layout === "decision" && all.some((i) => !i.rest))
    return missing("colons");
  if (layout === "timeline" && all.some((i) => !i.rest))
    return missing("dates");
  if (
    layout === "stats" &&
    all.some((i) => !i.rest || !isNumber(wordsOf(i.head)))
  )
    return missing("numbers", 0, MAX_NUMBER);
  return { items: all };
}

/** "Lea Martin" is LM, "Jean-Luc" is JL. */
export function initials(name: string): string {
  const words = name.split(/\s+/).filter((w) => /^\P{L}*\p{L}/u.test(w));
  const all = words.length > 1 ? [words[0]!, words.at(-1)!] : name.split("-");
  return all
    .slice(0, 2)
    .map((w) => /\p{L}\p{M}*/u.exec(w)?.[0] ?? "")
    .join("")
    .toLocaleUpperCase();
}

const PLACE = /^(\d{1,3})\s*[,;]\s*(\d{1,3})\s*:\s*/;
const placeIn = (text: string): [number, number] | null => {
  const m = PLACE.exec(text);
  const at = m && ([Number(m[1]), Number(m[2])] as [number, number]);
  return at && at[0] <= 100 && at[1] <= 100 ? at : null;
};
/** Points on an image: "30,40: The menu". With no place, in a row. */
export const pointsOf = (r: Reading, items: Item[]): Point[] =>
  items.map((item, i) => {
    const row = Math.round(((i + 1) / (items.length + 1)) * 100);
    const at = placeIn(item.own.replace(BOX, ""));
    if (!at || !item.rest) return { ...item, at: [row, 50] };
    // What was after the colon of its place is cut again, at its own.
    const [line, ...more] = item.rest.text.split("\n") as [string, ...string[]];
    const cut = atColon(line);
    const box = BOX.test(item.own) ? item.own.slice(0, 4) : "";
    const rest = [cut?.[1] ?? "", ...more].join("\n").trim();
    return {
      ...{ ...item, at },
      head: r.piece(`${box && `- ${box}`}${cut?.[0] ?? line}`, item.head.boxes),
      rest: textWords(rest).trim()
        ? { text: rest, boxes: item.rest.boxes }
        : undefined,
    };
  });
/** The text of a note with the point of this line at another place. */
export function movePoint(text: string, line: number, at: [number, number]) {
  const lines = text.split("\n");
  const start = /^\s*(?:[-*+]|\d{1,9}[.)])\s+(?:\[[ xX]\]\s+)?/;
  const mark = start.exec(lines[line] ?? "")?.[0];
  if (!mark) return text;
  const words = lines[line]!.slice(mark.length);
  const own = placeIn(words) ? words.replace(PLACE, "") : words;
  lines[line] = `${mark}${at.map(Math.round).join(",")}: ${own}`;
  return lines.join("\n");
}

// ---- Arrows

const ARROW = /\s*(?:-+>|→)\s*/;
const nameOf = (md: string) => textWords(md).replace(/\s+/g, " ").trim();
/** "- Request -> Review: by hand": the same name is the same box. */
export function flowOf(items: Item[]): Flow | Missing {
  const boxes: string[] = [];
  const known = new Map<string, number>();
  const arrows: Flow["arrows"] = [];
  const box = (name: string) => {
    const key = name.toLocaleLowerCase();
    if (!known.has(key)) known.set(key, boxes.push(name) - 1);
    return known.get(key)!;
  };
  for (const { own, items: inside } of items) {
    const names = own.replace(BOX, "").split(ARROW);
    const cut = atColon(names.at(-1)!);
    if (cut) names[names.length - 1] = cut[0];
    const at = names.map(nameOf);
    if (inside.length || at.length < 2 || at.some((name) => !name))
      return missing("arrows");
    const ids = at.map(box);
    for (let i = 1; i < ids.length; i++) {
      if (ids[i] === ids[i - 1]) return missing("arrows");
      const label = cut && i === ids.length - 1 ? nameOf(cut[1]) : "";
      arrows.push({ from: ids[i - 1]!, to: ids[i]!, label });
    }
  }
  if (boxes.length > FLOW_LIMIT.boxes)
    return missing("boxes", boxes.length, FLOW_LIMIT.boxes);
  if (arrows.length > FLOW_LIMIT.arrows)
    return missing("manyArrows", arrows.length, FLOW_LIMIT.arrows);
  return { boxes, arrows };
}

// ---- Who says what

/** The entries of a list, or the lines of the paragraphs that follow each
 * other from the first with a colon. */
export function turnsOf(
  r: Reading,
): { items: Item[]; from: number; to: number } | Missing {
  const [min, max] = LIST_LIMIT.dialogue;
  const isList = (b?: Block) => /_list$/.test(b?.kind ?? "");
  const speaks = (b: Block) =>
    b.kind === "paragraph" && !!atColon(r.lines[b.from]!.trim());
  const start = r.blocks.findIndex((b) => isList(b) || speaks(b));
  if (start < 0) return missing("speakers");
  let end = start;
  let items: Item[] = [];
  if (isList(r.blocks[start])) items = r.items(r.blocks[end++]!);
  else
    for (; r.blocks[end]?.kind === "paragraph"; end++) {
      const { from, to } = r.blocks[end]!;
      for (let line = from; line < to; line++) {
        const cut = atColon(r.lines[line]!.trim());
        items.push({
          head: r.piece(cut?.[0] ?? ""),
          ...(cut?.[1] && { rest: r.piece(cut[1]) }),
          ...{ items: [], line, own: r.lines[line]! },
        });
      }
    }
  items = items.map(whole);
  if (items.some((i) => !i.rest)) return missing("speakers");
  if (items.length < min) return missing("speakers");
  if (items.length > max) return missing("turns", items.length, max);
  return { items, from: r.blocks[start]!.from, to: r.blocks[end - 1]!.to };
}
