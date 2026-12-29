/** The looks of what is opened or presented. A theme is data: its colours are
 * worked out here, so that its words can always be read. */
import type { Layout } from "./layouts";
import { chars, LIMIT, type Color } from "./model";

export const NOTES = ["areas", "words", "slide"] as const;
export const FONT_KEYS = [
  "archivo-black",
  "familjen",
  "sofia-condensed",
] as const;
export const WORD_SIZES = ["normal", "large", "huge"] as const;
export type FontKey = (typeof FONT_KEYS)[number];
export type WordSize = (typeof WORD_SIZES)[number];
export interface Theme {
  id: string;
  name: string;
  /** "#rrggbb" */
  background: string;
  /** Where the colour of a note goes. */
  notes: (typeof NOTES)[number];
  /** Of the titles. */
  font: FontKey;
  /** How large the words may be; never how small. */
  size: WordSize;
}

/** Their files are in fonts/, and fonts.css names them. */
export const FONTS: Record<
  FontKey,
  { name: string; family: string; weight: number; words: boolean }
> = {
  "archivo-black": {
    name: "Archivo Black",
    family: '"Archivo Black"',
    weight: 400,
    words: false,
  },
  familjen: {
    name: "Familjen Grotesk",
    family: '"Familjen Grotesk"',
    weight: 600,
    words: true,
  },
  "sofia-condensed": {
    name: "Sofia Sans Condensed",
    family: '"Sofia Sans Condensed"',
    weight: 900,
    words: true,
  },
};

/** The first is that of a map with none. */
export const THEMES = [
  {
    id: "paper",
    name: "Paper",
    background: "#fafaf8",
    notes: "areas",
    font: "archivo-black",
    size: "normal",
  },
  {
    id: "night",
    name: "Night",
    background: "#1e2b43",
    notes: "words",
    font: "familjen",
    size: "large",
  },
  {
    id: "poster",
    name: "Poster",
    background: "#14110f",
    notes: "slide",
    font: "sofia-condensed",
    size: "huge",
  },
] as const satisfies Theme[];
export const PAPER: Theme = THEMES[0];
export type BuiltIn = (typeof THEMES)[number]["id"];
export const builtIn = (id: string): id is BuiltIn =>
  THEMES.some((t) => t.id === id);
export const themeOf = (id: string | undefined, own: Theme[] = []): Theme =>
  [...THEMES, ...own].find((t) => t.id === id) ?? PAPER;
/** What a team chooses of a theme, and no more. */
export const partsOfTheme = ({
  name,
  background,
  notes,
  font,
  size,
}: Omit<Theme, "id">) => ({ name, background, notes, font, size });
export const sameTheme = (a: Theme, b: Theme) =>
  JSON.stringify(partsOfTheme(a)) === JSON.stringify(partsOfTheme(b));
/** A name for a copy that none has: "Paper 2". */
export function copyName(name: string, taken: string[]): string {
  const start = [...name.replace(/ \d+$/, "")];
  for (let n = 2; ; n++) {
    const end = ` ${n}`;
    const next = start.slice(0, LIMIT.name - chars(end)).join("") + end;
    if (!taken.includes(next)) return next;
  }
}

/** The grounds that are offered; any other may be chosen. */
export const BACKGROUNDS = [
  ["white", "#fafaf8"],
  ["pale", "#f4fbfc"],
  ["navy", "#1e2b43"],
  ["black", "#14110f"],
] as const;

/** The colours of the notes: as on the map, in full, and next to that. */
export const NOTE_COLORS: Record<Color, [string, string, string]> = {
  yellow: ["#fce8a6", "#ffc61a", "#f09a00"],
  orange: ["#fbd3b0", "#ff6a2b", "#ffb894"],
  pink: ["#f8cfd8", "#ff8fb8", "#ff74a6"],
  purple: ["#e2d5f5", "#5527c9", "#431ba6"],
  blue: ["#cbe2f6", "#1f43f0", "#1733c4"],
  green: ["#cfe9cd", "#0a6b49", "#07563a"],
};

// ---- Colours

type Rgb = [number, number, number];
const rgb = (hex: string) =>
  [1, 3, 5].map((i) => parseInt(hex.slice(i, i + 2), 16)) as Rgb;
const hex = (c: Rgb) =>
  `#${c.map((v) => Math.round(v).toString(16).padStart(2, "0")).join("")}`;
const mix = (a: string, b: string, part: number) => {
  const [x, y] = [rgb(a), rgb(b)];
  return hex(x.map((v, i) => v + (y[i]! - v) * part) as Rgb);
};
function light(color: string) {
  const [r, g, b] = rgb(color).map((v) => {
    const s = v / 255;
    return s <= 0.04045 ? s / 12.92 : ((s + 0.055) / 1.055) ** 2.4;
  }) as Rgb;
  return 0.2126 * r + 0.7152 * g + 0.0722 * b;
}
/** WCAG's, from 1 to 21. */
export function contrast(a: string, b: string) {
  const [x, y] = [light(a), light(b)];
  return (Math.max(x, y) + 0.05) / (Math.min(x, y) + 0.05);
}
export const ENOUGH = 4.5;
/** For what is seen, not read. */
export const SEEN = 3;
const reads = (color: string, on: string[]) =>
  on.every((b) => contrast(color, b) >= ENOUGH);
/** Black or white can be read on any colour; ours, on most. */
function inkOn(back: string): string {
  const best = (all: string[]) =>
    all.sort((a, b) => contrast(b, back) - contrast(a, back))[0]!;
  const ours = best(["#1f2124", "#f7f5f0"]);
  return reads(ours, [back]) ? ours : best(["#000000", "#ffffff"]);
}
/** The colour, moved towards another as little as makes the test true. */
function moved(color: string, to: string, test: (c: string) => boolean) {
  for (let part = 0; part < 1; part += 0.05) {
    const c = mix(color, to, part);
    if (test(c)) return c;
  }
  return to;
}
/** As CSS has Office's colours: "214 42% 42%". */
function hsl(color: string) {
  const [r, g, b] = rgb(color).map((v) => v / 255) as Rgb;
  const [max, min] = [Math.max(r, g, b), Math.min(r, g, b)];
  const [d, l] = [max - min, (max + min) / 2];
  const s = d && d / (1 - Math.abs(2 * l - 1));
  const h = !d
    ? 0
    : max === r
      ? ((g - b) / d + 6) % 6
      : max === g
        ? (b - r) / d + 2
        : (r - g) / d + 4;
  return `${(h * 60).toFixed(2)} ${(s * 100).toFixed(2)}% ${(l * 100).toFixed(2)}%`;
}

/** What is quieter than the ink, and links, on all of these. */
const quiet = (ink: string, back: string, on: string[]) =>
  moved(mix(ink, back, 0.3), ink, (c) => reads(c, on));
const lighter = (ink: string, back: string) => light(ink) > light(back);
const linkOn = (ink: string, on: string[]) =>
  moved(lighter(ink, on[0]!) ? "#a9cbff" : "#1f4f8f", ink, (c) => reads(c, on));
/** Another tone of a ground, on which what is read there still is. */
const toneOf = (back: string, ink: string, part: number) => {
  const c = mix(back, ink, part);
  if (contrast(ink, c) >= ENOUGH + 0.6) return c;
  return mix(back, lighter(ink, back) ? "#000000" : "#ffffff", part * 1.5);
};

/** What a figure is drawn with. */
function marksOf(color: string, ink: string, on: string[]) {
  const seen = (c: string) => on.every((b) => contrast(c, b) >= SEEN);
  const mark = moved(color, ink, seen);
  const deep = moved(mark, ink, (c) =>
    on.every((b) => contrast(c, b) >= SEEN * 2),
  );
  const back = on[0]!;
  let pale = mark;
  for (let part = 0.05; part < 1; part += 0.05) {
    const c = mix(mark, back, part);
    if (!seen(c)) break;
    pale = c;
  }
  return { pale, mark, deep };
}
export interface Tone {
  back: string;
  ink: string;
}
/** That many tones of one colour, each with what is read on it. */
export const tonesOf = ({ pale, deep }: Paint, n: number): Tone[] =>
  Array.from({ length: n }, (_, i) => {
    const back = mix(deep, pale, n > 1 ? i / (n - 1) : 0);
    return { back, ink: inkOn(back) };
  });
export const toneOn = (back: string): Tone => ({ back, ink: inkOn(back) });

/** Over an image, dark enough for white on any. */
const VEIL = 0.66;
const COVER = {
  veil: `rgb(0 0 0 / ${VEIL})`,
  /** The lightest that can be behind the words. */
  back: mix("#ffffff", "#000000", VEIL),
};

/** The colours of a slide, by what each is for. */
export interface Paint {
  back: string;
  ink: string;
  /** What is said lower, on the back alone. */
  soft: string;
  /** The largest words. */
  lead: string;
  /** Under some of the words, or beside them. */
  area: string;
  /** The two columns, and the words of each. */
  first: string;
  firstInk: string;
  second: string;
  secondInk: string;
  /** What is drawn, from the quietest to the strongest, on the back and on
   * the area. */
  pale: string;
  mark: string;
  deep: string;
}
export function paintOf(
  theme: Theme,
  color: Color,
  layout: Layout | "",
): Paint {
  const { background: ground, notes } = theme;
  const [pastel, strong, near] = NOTE_COLORS[color];
  const all = (
    back: string,
    area: string,
    lead?: string,
    drawn = strong,
  ): Paint => {
    const ink = inkOn(back);
    const soft = quiet(ink, back, [back]);
    return {
      ...{ back, ink, soft, area, lead: lead ?? ink },
      ...{ first: back, firstInk: soft, second: area, secondInk: ink },
      ...marksOf(drawn, ink, [back, area]),
    };
  };
  if (layout === "cover") return all(COVER.back, "#000000", "#ffffff");
  if (notes === "slide") {
    const ink = inkOn(strong);
    const area = moved(near, strong, (c) => reads(ink, [c]));
    const first = ground;
    return {
      ...all(strong, area, undefined, ink),
      ...{ first, firstInk: inkOn(first), second: strong, secondInk: ink },
    };
  }
  const ink = inkOn(ground);
  if (notes === "areas") {
    const area = moved(pastel, ground, (c) => reads(ink, [c]));
    return layout === "" || layout === "statement"
      ? { ...all(area, area), ink, lead: ink }
      : all(ground, area);
  }
  const area = toneOf(ground, ink, 0.09);
  const on = layout === "callout" ? [ground, area] : [ground];
  const start = [pastel, strong].find((c) => reads(c, on)) ?? strong;
  const lead = moved(start, ink, (c) => reads(c, on));
  return {
    ...all(ground, area, lead, lead),
    ...{ first: area, firstInk: quiet(ink, area, [area]) },
    ...{ second: lead, secondInk: inkOn(lead) },
  };
}

/** Office's own names for the colours of a text, on a ground. */
function officeVars(back: string, ink: string) {
  const muted = toneOf(back, ink, 0.07);
  const on = [back, muted];
  return {
    background: hsl(back),
    card: hsl(back),
    popover: hsl(back),
    foreground: hsl(ink),
    muted: hsl(muted),
    accent: hsl(muted),
    "muted-foreground": hsl(quiet(ink, back, on)),
    border: hsl(mix(back, ink, 0.22)),
    input: hsl(mix(back, ink, 0.5)),
    link: hsl(linkOn(ink, on)),
    ring: hsl(linkOn(ink, on)),
  };
}
const asStyle = (vars: Record<string, string>) =>
  Object.fromEntries(Object.entries(vars).map(([k, v]) => [`--${k}`, v]));
const scheme = (ink: string, back: string) =>
  lighter(ink, back) ? "dark" : "light";
function fontVars({ font }: Theme) {
  const { family, weight, words } = FONTS[font];
  const office = "var(--font-sans, system-ui, sans-serif)";
  return {
    "title-font": `${family}, ${office}`,
    "title-weight": String(weight),
    "words-font": words ? `${family}, ${office}` : office,
  };
}

/** For the map while it is presented, and for an open page or card. */
export function groundStyle(theme: Theme): Record<string, string> {
  const ink = inkOn(theme.background);
  const vars = officeVars(theme.background, ink);
  return {
    ...asStyle({ ...vars, ...fontVars(theme), mark: `hsl(${vars.link})` }),
    color: ink,
    background: theme.background,
    "color-scheme": scheme(ink, theme.background),
  };
}
/** For an open note. */
export function slideStyle(
  theme: Theme,
  color: Color,
  layout: Layout | "",
): Record<string, string> {
  const p = paintOf(theme, color, layout);
  return {
    ...asStyle({
      ...officeVars(p.back, p.ink),
      ...fontVars(theme),
      ...{ soft: p.soft, lead: p.lead, area: p.area },
      ...{ first: p.first, "first-ink": p.firstInk },
      ...{ second: p.second, "second-ink": p.secondInk },
      ...{ drawn: p.mark, "drawn-ink": inkOn(p.mark), veil: COVER.veil },
    }),
    color: p.ink,
    background: p.back,
    "accent-color": p.ink,
    "color-scheme": scheme(p.ink, p.back),
  };
}
/** For a column, whose ground is its own. */
export const columnStyle = (back: string, ink: string) => ({
  ...asStyle(officeVars(back, ink)),
  color: ink,
  background: back,
  "accent-color": ink,
  "color-scheme": scheme(ink, back),
});
