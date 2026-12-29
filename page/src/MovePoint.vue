<script setup lang="ts">
import { computed, ref, watch } from "vue";

/** A place on an image, in percent from its top left, that the mouse, a
 * finger and the arrow keys move over what it is in. */
const props = defineProps<{
  at: [number, number];
  /** Without it, it stays where it is. */
  move: boolean;
  label: string;
}>();
const emit = defineEmits<{ moved: [at: [number, number]] }>();
/** Where it was moved to, until everybody has it there. */
const mine = ref<[number, number] | null>(null);
watch(
  () => props.at,
  () => (mine.value = null),
);
const now = computed(() => mine.value ?? props.at);
const within = (v: number) => Math.min(100, Math.max(0, Math.round(v)));
let held = false;
function take(e: PointerEvent) {
  held = true;
  (e.currentTarget as HTMLElement).setPointerCapture(e.pointerId);
}
function drag(e: PointerEvent) {
  if (!held) return;
  const b = (
    e.currentTarget as HTMLElement
  ).parentElement!.getBoundingClientRect();
  mine.value = [
    within(((e.clientX - b.left) / b.width) * 100),
    within(((e.clientY - b.top) / b.height) * 100),
  ];
}
function leave() {
  held = false;
  const at = mine.value;
  if (at && String(at) !== String(props.at)) emit("moved", at);
  else mine.value = null;
}
const WAYS: Record<string, [number, number]> = {
  ArrowLeft: [-1, 0],
  ArrowRight: [1, 0],
  ArrowUp: [0, -1],
  ArrowDown: [0, 1],
};
/** The same key would else go to the next thing of the map. */
function key(e: KeyboardEvent) {
  const way = WAYS[e.key];
  if (!way || e.ctrlKey || e.metaKey || e.altKey) return;
  e.preventDefault();
  e.stopPropagation();
  const by = e.shiftKey ? 10 : 1;
  const [x, y] = now.value;
  mine.value = [within(x + way[0] * by), within(y + way[1] * by)];
}
const place = computed(() => ({
  left: `${now.value[0]}%`,
  top: `${now.value[1]}%`,
}));
</script>

<template>
  <button
    v-if="move"
    type="button"
    :aria-label="label"
    :style="place"
    @pointerdown="take"
    @pointermove="drag"
    @pointerup="leave"
    @pointercancel="leave"
    @keydown="key"
    @keyup="leave"
    @blur="leave"
  >
    <slot />
  </button>
  <span v-else aria-hidden="true" :style="place"><slot /></span>
</template>
