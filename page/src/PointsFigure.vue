<script setup lang="ts">
import { computed, ref, watch } from "vue";
import type { Point } from "./figures";
import type { Words } from "./i18n";
import type { NoteEl } from "./model";
import NoteImage from "./NoteImage.vue";

/** The image of a note, with numbers where its entries say. */
const props = defineProps<{
  note: NoteEl;
  url?: string | null;
  points: Point[];
  /** The room there is, in pixels. */
  width: number;
  height: number;
  /** They can be moved. */
  move: boolean;
  canEdit: boolean;
  w: Words;
}>();
const emit = defineEmits<{
  point: [line: number, at: [number, number]];
  noImage: [];
}>();
/** Of the image: its width for a height of 1. */
const ratio = ref(16 / 9);
const box = computed(() => {
  const width = Math.min(props.width, props.height * ratio.value);
  return { width: `${width}px`, height: `${width / ratio.value}px` };
});
function loaded(e: Event) {
  const { naturalWidth, naturalHeight } = e.target as HTMLImageElement;
  if (naturalHeight) ratio.value = naturalWidth / naturalHeight;
}

/** The one that is being moved, until everybody has it there. */
const moved = ref<{ i: number; at: [number, number] } | null>(null);
watch(
  () => props.points,
  () => (moved.value = null),
);
const placeOf = (p: Point, i: number) =>
  moved.value?.i === i ? moved.value.at : p.at;
const within = (v: number) => Math.min(100, Math.max(0, Math.round(v)));
let held = -1;
function drag(e: PointerEvent, i: number) {
  if (held !== i) return;
  const el = (e.currentTarget as HTMLElement).parentElement!;
  const b = el.getBoundingClientRect();
  moved.value = {
    i,
    at: [
      within(((e.clientX - b.left) / b.width) * 100),
      within(((e.clientY - b.top) / b.height) * 100),
    ],
  };
}
function take(e: PointerEvent, i: number) {
  held = i;
  (e.currentTarget as HTMLElement).setPointerCapture(e.pointerId);
}
function leave() {
  held = -1;
  const m = moved.value;
  if (!m) return;
  const p = props.points[m.i];
  if (p && String(p.at) !== String(m.at)) emit("point", p.line, m.at);
  else moved.value = null;
}
const WAYS: Record<string, [number, number]> = {
  ArrowLeft: [-1, 0],
  ArrowRight: [1, 0],
  ArrowUp: [0, -1],
  ArrowDown: [0, 1],
};
/** The same key would else go to the next thing of the map. */
function key(e: KeyboardEvent, i: number) {
  const way = WAYS[e.key];
  if (!way || e.ctrlKey || e.metaKey || e.altKey) return;
  e.preventDefault();
  e.stopPropagation();
  const by = e.shiftKey ? 10 : 1;
  const [x, y] = placeOf(props.points[i]!, i);
  moved.value = { i, at: [within(x + way[0] * by), within(y + way[1] * by)] };
}
</script>

<template>
  <div class="f-pointed" :style="box" @load.capture="loaded">
    <NoteImage
      :note="note"
      :url="url"
      :can-edit="canEdit"
      :w="w"
      @take-off="emit('noImage')"
    />
    <component
      :is="move ? 'button' : 'span'"
      v-for="(p, i) in points"
      :key="i"
      class="f-disc"
      :type="move ? 'button' : undefined"
      :aria-label="move ? w.pointAt(i + 1) : undefined"
      :aria-hidden="move ? undefined : true"
      :style="{ left: `${placeOf(p, i)[0]}%`, top: `${placeOf(p, i)[1]}%` }"
      @pointerdown="move && take($event, i)"
      @pointermove="drag($event, i)"
      @pointerup="leave"
      @pointercancel="leave"
      @keydown="move && key($event, i)"
      @keyup="move && leave()"
      @blur="move && leave()"
      >{{ i + 1 }}</component
    >
  </div>
</template>
