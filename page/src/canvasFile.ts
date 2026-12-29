/** Maps as JSON Canvas 1.0 files: https://jsoncanvas.org/spec/1.0/. */
import {
  picturesOf,
  chars,
  clamp,
  COLORS,
  cut,
  LIMIT,
  NOTE,
  boxOf,
  type ArrowEl,
  type Color,
  type Thing,
} from "./model";
import { addressOf, linkOf } from "./place";

export const MAX_FILE = 1024 * 1024;

export class CanvasError extends Error {
  constructor(
    readonly why:
      | "tooLarge"
      | "notCanvas"
      | "tooManyThings"
      | "tooManyArrows"
      | "textTooLong",
    readonly size = 0,
    readonly text = "",
  ) {
    super(why);
  }
}

export type Draft<T> = T extends unknown
  ? Omit<T, "id" | "map"> & { key: string }
  : never;
export interface Read {
  things: Draft<Thing>[];
  arrows: Draft<ArrowEl>[];
  /** Files, by the key of the note that stands for each. */
  files: Map<string, string>;
  /** Pages and cards that addresses name, by key. */
  links: Map<string, { type: "page" | "card"; ref: string }>;
  leftOut: { backgrounds: number; arrows: number; others: number };
}

/** Obsidian's six colours, as it shows them. */
const PRESET: Color[] = ["pink", "orange", "yellow", "green", "blue", "purple"];
const HUE: Record<Color, number> = {
  pink: 350,
  orange: 28,
  yellow: 50,
  green: 130,
  blue: 205,
  purple: 270,
};
const PRESET_OF = Object.fromEntries(
  PRESET.map((c, i) => [c, String(i + 1)]),
) as Record<Color, string>;

export function colorOf(color: unknown): Color {
  if (typeof color !== "string") return "yellow";
  if (/^[1-6]$/.test(color)) return PRESET[Number(color) - 1]!;
  const hex = /^#([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(color);
  if (!hex) return "yellow";
  const [r, g, b] = hex.slice(1).map((h) => parseInt(h, 16) / 255) as [
    number,
    number,
    number,
  ];
  const max = Math.max(r, g, b);
  const d = max - Math.min(r, g, b);
  if (d < 0.05) return "yellow";
  const hue =
    60 *
    (max === r
      ? ((g - b) / d + 6) % 6
      : max === g
        ? (b - r) / d + 2
        : (r - g) / d + 4);
  const far = (c: Color) => {
    const a = Math.abs(HUE[c] - hue);
    return Math.min(a, 360 - a);
  };
  return [...COLORS].sort((a, b) => far(a) - far(b))[0]!;
}

const isText = (v: unknown): v is string => typeof v === "string";
const num = (v: unknown, or: number) =>
  typeof v === "number" && Number.isFinite(v) ? Math.round(v) : or;
const nameOf = (file: string) =>
  file.split("/").pop()!.replace(/\.md$/i, "").trim();
/** A page or a card that Map wrote as a title and its address. */
const written = (text: string) => {
  const lines = text.trim().split("\n");
  return lines.length > 1 && lines.length < 4 ? linkOf(lines.at(-1)!) : null;
};

export function readCanvas(text: string, size: number): Read {
  if (size > MAX_FILE) throw new CanvasError("tooLarge", size);
  let raw: any;
  try {
    raw = JSON.parse(text);
  } catch {
    throw new CanvasError("notCanvas");
  }
  const nodes = raw?.nodes ?? [];
  const edges = raw?.edges ?? [];
  if (
    !raw ||
    typeof raw !== "object" ||
    Array.isArray(raw) ||
    !("nodes" in raw || "edges" in raw) ||
    !Array.isArray(nodes) ||
    !Array.isArray(edges)
  )
    throw new CanvasError("notCanvas");
  if (nodes.length > LIMIT.things)
    throw new CanvasError("tooManyThings", nodes.length);
  if (edges.length > LIMIT.arrows)
    throw new CanvasError("tooManyArrows", edges.length);

  const out: Read = {
    things: [],
    arrows: [],
    files: new Map(),
    links: new Map(),
    leftOut: { backgrounds: 0, arrows: 0, others: 0 },
  };
  const short = (words: string, limit: number) => {
    if (chars(words) > limit)
      throw new CanvasError("textTooLong", chars(words), cut(words, 40));
    return words;
  };
  const known = new Set<string>();
  for (const n of nodes) {
    if (!n || typeof n !== "object" || !isText(n.id) || known.has(n.id)) {
      out.leftOut.others++;
      continue;
    }
    const at = {
      key: n.id as string,
      x: clamp(num(n.x, 0), -1e6, 1e6),
      y: clamp(num(n.y, 0), -1e6, 1e6),
    };
    const note = (words: string) =>
      out.things.push({
        ...at,
        type: "note",
        w: clamp(num(n.width, NOTE.w), 80, 1200),
        h: clamp(num(n.height, NOTE.h), 60, 1200),
        text: short(words, LIMIT.note),
        color: colorOf(n.color),
      });
    if (n.type === "group") {
      if (n.background) out.leftOut.backgrounds++;
      out.things.push({
        ...at,
        type: "group",
        w: clamp(num(n.width, 480), 120, 20_000),
        h: clamp(num(n.height, 320), 100, 20_000),
        title: short(isText(n.label) ? n.label : "", LIMIT.name),
        ...(isText(n.color) && { color: colorOf(n.color) }),
      });
    } else if (n.type === "text" && isText(n.text)) {
      const link = written(n.text);
      if (link) out.links.set(n.id, link);
      note(n.text);
    } else if (n.type === "file" && isText(n.file)) {
      out.files.set(n.id, nameOf(n.file));
      note(nameOf(n.file));
    } else if (n.type === "link" && isText(n.url)) {
      const link = linkOf(n.url);
      if (link) out.links.set(n.id, link);
      note(n.url);
    } else {
      out.leftOut.others++;
      continue;
    }
    known.add(n.id);
  }
  const drawn = new Set<string>();
  for (const e of edges) {
    if (
      !e ||
      !isText(e.id) ||
      drawn.has(e.id) ||
      !known.has(e.fromNode) ||
      !known.has(e.toNode) ||
      e.fromNode === e.toNode
    ) {
      out.leftOut.arrows++;
      continue;
    }
    drawn.add(e.id);
    out.arrows.push({
      key: e.id,
      type: "arrow",
      from: e.fromNode,
      to: e.toNode,
      label: short(isText(e.label) ? e.label : "", LIMIT.name),
    });
  }
  return out;
}

/** The things of a file, once Office said which pages and cards there are. */
export function placed(
  read: Read,
  found: Map<string, { type: "page" | "card"; ref: string }>,
): Draft<Thing>[] {
  return read.things.map((t) => {
    const at = found.get(t.key);
    if (!at || t.type !== "note") return t;
    const { key, x, y, w } = t;
    return { key, x, y, w: clamp(w, 160, 600), ...at };
  });
}

/** A map as a file. `titleOf` is null for what the team cannot open: then
 * `gone` says so, and no title goes out. */
export function writeCanvas(
  things: Thing[],
  arrows: ArrowEl[],
  titleOf: (t: Thing) => string | null,
  gone: string,
  office: string,
): string {
  // Groups first: in the format, the first is the furthest back.
  const back = [...things].sort(
    (a, b) => Number(b.type === "group") - Number(a.type === "group"),
  );
  const nodes = back.map((t) => {
    const b = boxOf(t);
    const at = { id: t.id, x: b.x, y: b.y, width: b.w, height: b.h };
    if (t.type === "group")
      return {
        ...at,
        type: "group",
        label: t.title,
        ...(t.color && { color: PRESET_OF[t.color] }),
      };
    if (t.type === "note")
      return {
        ...at,
        type: "text",
        text:
          t.text ||
          picturesOf(t)
            .map((p) => p.alt)
            .filter(Boolean)
            .join("\n"),
        color: PRESET_OF[t.color],
      };
    const title = titleOf(t);
    const text =
      title === null
        ? gone
        : t.type === "submap"
          ? title
          : `${title}\n\n${addressOf(t.type, t.ref, office)}`;
    return { ...at, type: "text", text };
  });
  const there = new Set(things.map((t) => t.id));
  const edges = arrows
    .filter((a) => there.has(a.from) && there.has(a.to))
    .map(({ id, from, to, label }) => ({
      id,
      fromNode: from,
      toNode: to,
      ...(label && { label }),
    }));
  return JSON.stringify({ nodes, edges }, null, "\t");
}
