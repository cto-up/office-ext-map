<script setup lang="ts">
import { computed, ref } from "vue";
import type { Point } from "./figures";
import type { Words } from "./i18n";
import type { NoteEl } from "./model";
import MovePoint from "./MovePoint.vue";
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
</script>

<template>
  <div class="f-pointed" :style="box" @load.capture="loaded">
    <NoteImage
      :alt="note.imageAlt"
      :url="url"
      :can-edit="canEdit"
      :w="w"
      @take-off="emit('noImage')"
    />
    <MovePoint
      v-for="(p, i) in points"
      :key="i"
      class="f-disc"
      :at="p.at"
      :move="move"
      :label="w.pointAt(i + 1)"
      @moved="(at) => emit('point', p.line, at)"
      >{{ i + 1 }}</MovePoint
    >
  </div>
</template>
