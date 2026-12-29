<script setup lang="ts">
import { computed, onBeforeUnmount, onMounted, ref, useTemplateRef } from "vue";
import type { Words } from "./i18n";
import type { ImageFit } from "./model";
import NoteImage from "./NoteImage.vue";

/** A place for an image, which it fills or is whole in. */
const props = defineProps<{
  alt?: string;
  /** As NoteImage has it. */
  url?: string | null;
  fit?: ImageFit | "";
  /** What is never cut off, in percent. */
  focus?: [number, number];
  canEdit: boolean;
  w: Words;
}>();
defineEmits<{ takeOff: [] }>();

/** Less than this is cut off of an image that nobody said how to fit. */
const LITTLE = 0.2;
const root = useTemplateRef<HTMLElement>("root");
/** Widths for a height of 1: of the image, and of its place. */
const its = ref(0);
const place = ref(0);
const fills = computed(() => {
  if (props.fit) return props.fit === "fill";
  const [a, b] = [its.value, place.value];
  return a > 0 && b > 0 && Math.min(a, b) / Math.max(a, b) > 1 - LITTLE;
});
function loaded(e: Event) {
  const { naturalWidth, naturalHeight } = e.target as HTMLImageElement;
  its.value = naturalWidth / naturalHeight;
}
const watcher = new ResizeObserver(() => {
  const el = root.value;
  if (el) place.value = el.clientWidth / (el.clientHeight || 1);
});
onMounted(() => watcher.observe(root.value!));
onBeforeUnmount(() => watcher.disconnect());
</script>

<template>
  <div
    ref="root"
    class="photo"
    :class="{ fills }"
    :style="{ '--focus': focus && `${focus[0]}% ${focus[1]}%` }"
    @load.capture="loaded"
  >
    <NoteImage
      :alt="alt"
      :url="url"
      :can-edit="canEdit"
      :w="w"
      @take-off="$emit('takeOff')"
    />
  </div>
</template>
