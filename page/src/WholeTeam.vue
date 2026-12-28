<script setup lang="ts">
import type { OfficeApp } from "office-ext-sdk";
import {
  computed,
  onBeforeUnmount,
  onMounted,
  reactive,
  ref,
  useTemplateRef,
  watch,
} from "vue";
import DropDown from "./DropDown.vue";
import { dotAt, titled, type Dot } from "./graph";
import Icon from "./Icon.vue";
import type { Words } from "./i18n";
import { fit, unionOf, zoomAt, type View } from "./model";
import type { NetStore } from "./useNet";

const props = defineProps<{
  app: OfficeApp;
  store: NetStore;
  mine: Set<string>;
  narrow: boolean;
  canEdit: boolean;
  w: Words;
}>();
const emit = defineEmits<{
  around: [page: string];
  open: [page: string];
  add: [page: { id: string; title: string }];
}>();

const { net, truncated, reading, failed } = props.store;
if (!net.value) void props.store.read();

const books = ref<string[]>([]);
const alone = ref(false);
const list = ref(props.narrow);
const picked = ref("");
const dot = computed(() => net.value?.dots.find((d) => d.id === picked.value));
const notebooks = computed(() =>
  [...new Set(net.value?.dots.map((d) => d.notebook))].sort((a, b) =>
    a.localeCompare(b, props.app.context.locale),
  ),
);
const toggle = (name: string) => {
  if (!name) books.value = [];
  else if (books.value.includes(name))
    books.value = books.value.filter((b) => b !== name);
  else books.value = [...books.value, name];
};
const isShown = (d: Dot) =>
  (!books.value.length || books.value.includes(d.notebook)) &&
  (!alone.value || !d.links);
const shown = computed(() => net.value?.dots.filter(isShown) ?? []);
const rows = computed(() =>
  [...shown.value].sort(
    (a, b) =>
      b.links - a.links ||
      a.title.localeCompare(b.title, props.app.context.locale),
  ),
);
const near = computed(() => {
  const all = net.value;
  const at = all ? all.dots.findIndex((d) => d.id === picked.value) : -1;
  return new Set(
    at < 0 ? [] : [...all!.near[at]!].map((i) => all!.dots[i]!.id),
  );
});

// ---- The picture

const box = useTemplateRef<HTMLElement>("box");
const canvas = useTemplateRef<HTMLCanvasElement>("canvas");
const size = reactive({ w: 0, h: 0 });
const view = ref<View>({ tx: 0, ty: 0, zoom: 1 });
let fitted = false;
const fitAll = () => {
  const dots = net.value?.dots ?? [];
  view.value = fit(
    unionOf(
      dots.map((d) => ({
        x: d.x - d.r,
        y: d.y - d.r,
        w: 2 * d.r,
        h: 2 * d.r + 16,
      })),
    ),
    size.w,
    size.h,
    1.6,
  );
  fitted = dots.length > 0;
};
const watcher = new ResizeObserver(() => {
  const r = box.value?.getBoundingClientRect();
  if (!r?.width) return;
  Object.assign(size, { w: r.width, h: r.height });
  if (!fitted) fitAll();
});
watch(box, (el, was) => {
  if (was) watcher.unobserve(was);
  if (el) watcher.observe(el);
});
watch(net, () => {
  if (size.w) fitAll();
});

const widths = new Map<string, number>();
const names = computed(() => {
  const g = canvas.value?.getContext("2d");
  if (!g) return new Set<string>();
  g.font = font.value;
  return titled(
    shown.value,
    view.value.zoom,
    new Set([picked.value, ...near.value]),
    (t) => {
      let n = widths.get(t);
      if (n === undefined) widths.set(t, (n = g.measureText(t).width));
      return n;
    },
  );
});
const font = ref("12px sans-serif");
const look = ref({ dot: "", ink: "", line: "", mark: "", back: "" });
function readLook() {
  const css = getComputedStyle(document.documentElement);
  const of = (name: string) => `hsl(${css.getPropertyValue(name)})`;
  look.value = {
    dot: of("--input"),
    ink: of("--foreground"),
    line: `hsl(${css.getPropertyValue("--input")} / 0.45)`,
    mark: css.getPropertyValue("--link") ? of("--link") : of("--ring"),
    back: of("--background"),
  };
  font.value = `12px ${getComputedStyle(document.body).fontFamily}`;
  widths.clear();
}
const stopTheme = props.app.onTheme(readLook);
onMounted(readLook);

let asked = 0;
const redraw = () => {
  asked ||= requestAnimationFrame(() => {
    asked = 0;
    draw();
  });
};
watch([view, shown, picked, look, size, canvas], redraw, {
  deep: true,
  flush: "post",
});
onBeforeUnmount(() => {
  cancelAnimationFrame(asked);
  watcher.disconnect();
  stopTheme();
});

function draw() {
  const el = canvas.value;
  const all = net.value;
  if (!el || !all || !size.w) return;
  const by = devicePixelRatio || 1;
  const [wide, high] = [Math.round(size.w * by), Math.round(size.h * by)];
  if (el.width !== wide || el.height !== high) {
    el.width = wide;
    el.height = high;
  }
  const g = el.getContext("2d")!;
  const { tx, ty, zoom } = view.value;
  const c = look.value;
  g.setTransform(by, 0, 0, by, 0, 0);
  g.clearRect(0, 0, size.w, size.h);
  const X = (d: Dot) => d.x * zoom + tx;
  const Y = (d: Dot) => d.y * zoom + ty;
  const on = new Set(shown.value.map((d) => d.id));
  const lines = (marked: boolean) => {
    g.beginPath();
    for (const [i, j] of all.links) {
      const [a, b] = [all.dots[i]!, all.dots[j]!];
      if (!on.has(a.id) || !on.has(b.id)) continue;
      const mine = a.id === picked.value || b.id === picked.value;
      if (mine !== marked) continue;
      g.moveTo(X(a), Y(a));
      g.lineTo(X(b), Y(b));
    }
    g.strokeStyle = marked ? c.mark : c.line;
    g.lineWidth = marked ? 1.5 : 1;
    g.stroke();
  };
  lines(false);
  lines(true);
  for (const strong of [false, true]) {
    g.beginPath();
    for (const d of shown.value) {
      if ((d.id === picked.value || near.value.has(d.id)) !== strong) continue;
      const r = Math.max(2, d.r * Math.min(1.4, Math.sqrt(zoom)));
      g.moveTo(X(d) + r, Y(d));
      g.arc(X(d), Y(d), r, 0, 7);
    }
    g.fillStyle = strong ? c.ink : c.dot;
    g.fill();
  }
  const mid = shown.value.find((d) => d.id === picked.value);
  if (mid) {
    g.beginPath();
    g.arc(X(mid), Y(mid), mid.r * Math.min(1.4, Math.sqrt(zoom)) + 4, 0, 7);
    g.strokeStyle = c.mark;
    g.lineWidth = 2;
    g.stroke();
  }
  g.font = font.value;
  g.textAlign = "center";
  g.textBaseline = "top";
  g.lineWidth = 3;
  g.strokeStyle = c.back;
  g.fillStyle = c.ink;
  for (const d of shown.value) {
    if (!names.value.has(d.id)) continue;
    const y = Y(d) + d.r * Math.min(1.4, Math.sqrt(zoom)) + 4;
    g.strokeText(d.title, X(d), y);
    g.fillText(d.title, X(d), y);
  }
}

// ---- Moving around

const fingers = new Map<number, { x: number; y: number }>();
let from: {
  x: number;
  y: number;
  view: View;
  far: number;
  moved: boolean;
} | null = null;
const spot = (e: MouseEvent) => {
  const r = box.value!.getBoundingClientRect();
  return { x: e.clientX - r.left, y: e.clientY - r.top };
};
const mean = () => {
  const all = [...fingers.values()];
  const x = all.reduce((s, p) => s + p.x, 0) / all.length;
  const y = all.reduce((s, p) => s + p.y, 0) / all.length;
  const far =
    all.length > 1
      ? Math.hypot(all[0]!.x - all[1]!.x, all[0]!.y - all[1]!.y)
      : 0;
  return { x, y, far };
};
const hold = (moved = false) =>
  (from = fingers.size ? { ...mean(), view: view.value, moved } : null);
function down(e: PointerEvent) {
  if (e.button) return;
  canvas.value!.setPointerCapture(e.pointerId);
  fingers.set(e.pointerId, spot(e));
  hold(fingers.size > 1);
}
function move(e: PointerEvent) {
  if (!from || !fingers.has(e.pointerId)) return;
  fingers.set(e.pointerId, spot(e));
  const now = mean();
  if (!from.moved && Math.hypot(now.x - from.x, now.y - from.y) < 4) return;
  from.moved = true;
  const v = from.far
    ? zoomAt(from.view, from.x, from.y, (from.view.zoom * now.far) / from.far)
    : from.view;
  view.value = { ...v, tx: v.tx + now.x - from.x, ty: v.ty + now.y - from.y };
}
function up(e: PointerEvent) {
  const was = from;
  fingers.delete(e.pointerId);
  hold(true);
  if (!was || was.moved) return;
  const p = spot(e);
  const { tx, ty, zoom } = view.value;
  picked.value =
    dotAt(shown.value, (p.x - tx) / zoom, (p.y - ty) / zoom, zoom)?.id ?? "";
}
function gone(e: PointerEvent) {
  fingers.delete(e.pointerId);
  hold(true);
}
function wheel(e: WheelEvent) {
  const p = spot(e);
  view.value =
    e.ctrlKey || e.metaKey
      ? zoomAt(
          view.value,
          p.x,
          p.y,
          view.value.zoom * Math.exp(-e.deltaY / 200),
        )
      : {
          ...view.value,
          tx: view.value.tx - e.deltaX,
          ty: view.value.ty - e.deltaY,
        };
}
const zoomBy = (by: number) =>
  (view.value = zoomAt(
    view.value,
    size.w / 2,
    size.h / 2,
    view.value.zoom * by,
  ));
function key(e: KeyboardEvent) {
  const by = 60;
  const way = {
    ArrowLeft: [by, 0],
    ArrowRight: [-by, 0],
    ArrowUp: [0, by],
    ArrowDown: [0, -by],
  }[e.key];
  if (way)
    view.value = {
      ...view.value,
      tx: view.value.tx + way[0]!,
      ty: view.value.ty + way[1]!,
    };
  else if (e.key === "+" || e.key === "=") zoomBy(1.25);
  else if (e.key === "-") zoomBy(0.8);
  else return;
  e.preventDefault();
}
</script>

<template>
  <div class="team">
    <p v-if="failed" class="note wrong" role="alert">
      {{ failed }}
      <button type="button" class="text" @click="store.read()">
        {{ w.retry }}
      </button>
    </p>
    <p v-else-if="!net" class="note muted" role="status">{{ w.placing }}</p>
    <p v-else-if="!net.dots.length" class="note" role="status">
      {{ w.noPages }}
    </p>
    <template v-else>
      <div v-if="!list" ref="box" class="picture">
        <canvas
          ref="canvas"
          tabindex="0"
          role="img"
          :aria-label="w.netName(shown.length, net.links.length)"
          @pointerdown="down"
          @pointermove="move"
          @pointerup="up"
          @pointercancel="gone"
          @wheel.prevent="wheel"
          @keydown="key"
        />
        <div v-if="dot && isShown(dot)" class="floating about" role="status">
          <p class="muted small" dir="auto">
            {{ dot.notebook }}, {{ w.linkCount(dot.links)
            }}<template v-if="mine.has(dot.id)">. {{ w.onTheMap }}</template>
          </p>
          <p class="said" dir="auto">{{ dot.title || w.untitled }}</p>
          <div class="acts">
            <button type="button" class="text" @click="emit('open', dot.id)">
              {{ w.open }}
            </button>
            <button type="button" class="text" @click="emit('around', dot.id)">
              {{ w.aroundThis }}
            </button>
            <button
              v-if="canEdit && !mine.has(dot.id)"
              type="button"
              class="text"
              @click="emit('add', dot)"
            >
              {{ w.add }}
            </button>
          </div>
        </div>
        <div class="zoom floating">
          <button
            type="button"
            class="square"
            :aria-label="w.zoomOut"
            :title="w.zoomOut"
            @click="zoomBy(0.8)"
          >
            <Icon name="minus" />
          </button>
          <span class="percent">{{ Math.round(view.zoom * 100) }}%</span>
          <button
            type="button"
            class="square"
            :aria-label="w.zoomIn"
            :title="w.zoomIn"
            @click="zoomBy(1.25)"
          >
            <Icon name="plus" />
          </button>
          <button
            type="button"
            class="square"
            :aria-label="w.fitPages"
            :title="w.fitPages"
            @click="fitAll"
          >
            <Icon name="fit" />
          </button>
        </div>
      </div>
      <div class="filters">
        <DropDown
          class="quiet"
          many
          :up="!list && !narrow"
          :choices="[
            { id: '', label: w.allNotebooks, on: !books.length },
            ...notebooks.map((b) => ({
              id: b,
              label: b,
              on: books.includes(b),
            })),
          ]"
          @pick="toggle"
        >
          <span dir="auto">{{
            books.length === 1
              ? books[0]
              : books.length
                ? w.notebooks(books.length)
                : w.allNotebooks
          }}</span
          ><Icon name="down" />
        </DropDown>
        <button
          type="button"
          class="quiet"
          :aria-pressed="alone"
          @click="alone = !alone"
        >
          {{ w.withoutLinks }}
        </button>
        <button type="button" class="quiet" @click="list = !list">
          {{ list ? w.asPicture : w.asList }}
        </button>
        <button
          type="button"
          class="square"
          :aria-label="w.refresh"
          :title="w.refresh"
          :disabled="reading"
          @click="store.read()"
        >
          <Icon name="refresh" />
        </button>
        <p class="muted small grow" role="status">
          <template v-if="truncated">{{ w.tooManyPages }} </template>
          <template v-if="!shown.length">{{ w.noneLeft }}</template>
          <template v-else-if="!list">{{
            dot ? w.dotsHint : w.dotsPick
          }}</template>
        </p>
      </div>
      <div v-if="list" class="rows">
        <h2 v-if="rows.length">{{ w.mostFirst }}</h2>
        <ul>
          <li v-for="d in rows" :key="d.id" class="near">
            <button type="button" class="row" @click="emit('around', d.id)">
              <Icon name="page" />
              <span class="grow">
                <span class="said" dir="auto">{{ d.title || w.untitled }}</span>
                <span class="muted small" dir="auto"
                  >{{ d.notebook }}, {{ w.linkCount(d.links) }}</span
                >
              </span>
            </button>
            <button
              type="button"
              class="text"
              :aria-label="`${w.open}: ${d.title}`"
              @click="emit('open', d.id)"
            >
              {{ w.open }}
            </button>
            <span v-if="mine.has(d.id)" class="muted small on">{{
              w.onTheMap
            }}</span>
            <button
              v-else-if="canEdit"
              type="button"
              class="square"
              :aria-label="w.addThis(d.title)"
              :title="w.addThis(d.title)"
              @click="emit('add', d)"
            >
              <Icon name="plus" />
            </button>
          </li>
        </ul>
      </div>
    </template>
  </div>
</template>
