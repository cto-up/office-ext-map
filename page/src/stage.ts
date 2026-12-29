/** The stage: a thing opened on the map, the room the others make for it, and
 * the way of the view from one to the next. */
import {
  clamp,
  fit,
  middle,
  pictureOf,
  unionOf,
  type Box,
  type View,
} from "./model";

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

/** Less than nothing for one that is larger than the screen: it shrinks, and
 * the others stay. */
const more = (o: Opening) => ({
  w: (o.w - o.box.w) * o.p,
  h: (o.h - o.box.h) * o.p,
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
    if (o.id !== id) {
      by.w = Math.max(0, by.w);
      by.h = Math.max(0, by.h);
    }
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

/** How large a thing opens, on the map: almost the whole screen, with a thin
 * edge of the map around it. */
export function openSize(screen: Size): Size {
  const zoom = stageZoom(screen);
  const edge = screen.w < 600 ? 10 : 20;
  return {
    w: Math.round(Math.max(240, screen.w - 2 * edge) / zoom),
    h: Math.round(Math.max(200, screen.h - 2 * edge) / zoom),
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

/** Straight into something, or out of it: what is there grows in place. */
export function dive(from: View, to: View, screen: Size) {
  const centre = (v: View) => ({
    x: (screen.w / 2 - v.tx) / v.zoom,
    y: (screen.h / 2 - v.ty) / v.zoom,
  });
  const [a, b] = [centre(from), centre(to)];
  const flat = Math.abs(to.zoom / from.zoom - 1) < 0.01;
  return {
    ms: 720,
    at(t: number): View {
      if (t >= 1) return to;
      const e = ease(t);
      const zoom = from.zoom * (to.zoom / from.zoom) ** e;
      const p = flat
        ? e
        : (1 / zoom - 1 / from.zoom) / (1 / to.zoom - 1 / from.zoom);
      const x = a.x + (b.x - a.x) * p;
      const y = a.y + (b.y - a.y) * p;
      return { zoom, tx: screen.w / 2 - x * zoom, ty: screen.h / 2 - y * zoom };
    },
  };
}

/** The view of the card of a map in which its picture is where the map itself
 * is once opened. `seen` is what one then sees of it. */
export function viewInto(card: Box, seen: Box[], screen: Size): View {
  if (!seen.length) return fit(card, screen.w, screen.h, 8);
  const all = unionOf(seen);
  const to = fit(all, screen.w, screen.h);
  const p = pictureOf(card);
  const scale = Math.min(p.w / all.w, p.h / all.h);
  const zoom = to.zoom / scale;
  const x = p.x + (p.w - all.w * scale) / 2;
  const y = p.y + (p.h - all.h * scale) / 2;
  return {
    zoom,
    tx: to.tx + all.x * to.zoom - x * zoom,
    ty: to.ty + all.y * to.zoom - y * zoom,
  };
}
