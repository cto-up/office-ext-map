<script setup lang="ts">
import { onBeforeUnmount, onMounted, ref, useTemplateRef } from "vue";
import type { Words } from "./i18n";
import type { NoteEl } from "./model";
import NoteSlide from "./NoteSlide.vue";
import { shownAs } from "./layouts";
import { slideStyle, type Theme } from "./themes";
import type { UrlOf } from "./useImages";

/** The picture of a note as it is on a screen, made small. */
defineProps<{
  note: NoteEl;
  theme: Theme;
  /** Of an image, as NoteImage has it. */
  urlOf: UrlOf;
  w: Words;
}>();
const W = 1280;
const H = 720;
const root = useTemplateRef<HTMLElement>("root");
/** 0 until it is on the page: nothing can be measured before. */
const k = ref(0);
const watcher = new ResizeObserver(
  ([e]) => (k.value = e!.contentRect.width / W),
);
onMounted(() => watcher.observe(root.value!));
onBeforeUnmount(() => watcher.disconnect());
</script>

<template>
  <span ref="root" class="small-slide" inert>
    <span
      v-if="k"
      class="sheet note"
      :style="[
        slideStyle(theme, note.color, shownAs(note).layout),
        { width: `${W}px`, height: `${H}px`, scale: k },
      ]"
    >
      <NoteSlide
        :note="note"
        :theme="theme"
        :url-of="urlOf"
        :width="W"
        :height="H"
        :can-edit="false"
        :w="w"
      />
    </span>
  </span>
</template>
