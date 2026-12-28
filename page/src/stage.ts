/** The stage: a thing opened on the map, the room the others make for it, and
 * the way of the view from one to the next. */
import { chars, clamp, middle, type Box, type Thing, type View } from "./model";

/** A thing on its way to being open: p goes from 0 to 1, and back. */
export interface Opening {
  id: string;
  p: number;
  /** Its place on the map, and its size once open. */
  box: Box;
  w: number;
  h: number;
}
type Size = { w: number; h: number };

const more = (o: Opening) => ({
  w: Math.max(0, o.w - o.box.w) * o.p,
  h: Math.max(0, o.h - o.box.h) * o.p,
});
/** How far a line of the map goes when `size` from `from` on grows by `by`,
 * half on each side. */
const pushed = (at: number, from: number, size: number, by: number) =>
  by * (clamp((at - from) / size, 0, 1) - 0.5);

/** Where a box is while things are open. The map opens like a book around
 * them: what is lined up stays so, and nothing comes to lie on anything. A
 * group grows with what is in it. */
export function roomFor(
  b: Box,
  opened: Opening[],
  { id = "", group = false } = {},
): Box {
  let { x, y, w, h } = b;
  const m = middle(b);
  for (const o of opened) {
    const by = more(o);
    if (o.id === id) {
      x -= by.w / 2;
      y -= by.h / 2;
      w += by.w;
      h += by.h;
    } else if (group) {
      const left = pushed(b.x, o.box.x, o.box.w, by.w);
      const top = pushed(b.y, o.box.y, o.box.h, by.h);
      x += left;
      y += top;
      w += pushed(b.x + b.w, o.box.x, o.box.w, by.w) - left;
      h += pushed(b.y + b.h, o.box.y, o.box.h, by.h) - top;
    } else {
      x += pushed(m.x, o.box.x, o.box.w, by.w);
      y += pushed(m.y, o.box.y, o.box.h, by.h);
    }
  }
  return { x, y, w, h };
}

/** A wide screen, often at the end of a room, is read from further away. */
export const stageZoom = (screen: Size) => clamp(screen.w / 1280, 1, 1.6);

const TALL = { page: 620, card: 340, note: 620 };
/** How large a thing opens, on the map: its neighbours stay in sight. */
export function openSize(
  t: Exclude<Thing, { type: "group" }>,
  screen: Size,
  /** A page that has no more than its first lines. */
  short = false,
): Size {
  const zoom = stageZoom(screen);
  const wide = screen.w / zoom;
  const w = Math.min(wide - 24, clamp(wide * 0.52, 480, 680));
  let h = short ? TALL.card : TALL[t.type];
  if (t.type === "note") {
    const lines = t.text
      .split("\n")
      .reduce((n, l) => n + Math.max(1, Math.ceil((chars(l) * 11.5) / w)), 0);
    h = clamp(190 + lines * 32, 280, h);
  }
  return {
    w: Math.round(w),
    h: Math.round(Math.max(200, Math.min(h, (screen.h - 130) / zoom))),
  };
}

/** The view with this in its middle. */
export function viewOn(box: Box, zoom: number, screen: Size): View {
  const { x, y } = middle(box);
  return { zoom, tx: screen.w / 2 - x * zoom, ty: screen.h / 2 - y * zoom };
}

export const ease = (t: number) =>
  t < 0.5 ? 4 * t ** 3 : 1 - (2 - 2 * t) ** 3 / 2;

/** From one view to another: over a long way it steps back, then lands. */
export function travel(from: View, to: View, screen: Size) {
  const centre = (v: View) => ({
    x: (screen.w / 2 - v.tx) / v.zoom,
    y: (screen.h / 2 - v.ty) / v.zoom,
  });
  const [a, b] = [centre(from), centre(to)];
  const far =
    (Math.hypot(b.x - a.x, b.y - a.y) * Math.min(from.zoom, to.zoom)) /
    Math.max(1, screen.w);
  const back = Math.min(0.4, far * 0.35);
  return {
    ms: Math.round(480 + Math.min(420, far * 420)),
    at(t: number): View {
      if (t >= 1) return to;
      const e = ease(t);
      const zoom =
        from.zoom *
        (to.zoom / from.zoom) ** e *
        (1 - back * Math.sin(Math.PI * e));
      const x = a.x + (b.x - a.x) * e;
      const y = a.y + (b.y - a.y) * e;
      return { zoom, tx: screen.w / 2 - x * zoom, ty: screen.h / 2 - y * zoom };
    },
  };
}
