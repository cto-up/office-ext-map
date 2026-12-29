<script setup lang="ts">
import { computed } from "vue";
import DialogBox from "./DialogBox.vue";
import type { Words } from "./i18n";
import { LAYOUTS, partsOf } from "./layouts";
import type { NoteEl } from "./model";
import Pictures from "./Pictures.vue";
import SmallSlide from "./SmallSlide.vue";
import type { Theme } from "./themes";
import type { UrlOf } from "./useImages";

/** The layouts of a note, each drawn with its own words. */
const props = defineProps<{
  note: NoteEl;
  theme: Theme;
  /** Of an image, as NoteImage has it. */
  urlOf: UrlOf;
  w: Words;
}>();
const emit = defineEmits<{
  close: [];
  pick: [layout: NoteEl["layout"]];
}>();
const choices = computed(() =>
  (["", ...LAYOUTS] as const).map((id) => {
    const parts = id && partsOf(props.note, id);
    return {
      id,
      label: props.w.layouts[id],
      off:
        parts && "needs" in parts
          ? props.w.needs[parts.needs](parts.n ?? 0, parts.max ?? 0)
          : undefined,
      note: { ...props.note, layout: id },
    };
  }),
);
</script>

<template>
  <DialogBox
    class="wide"
    :heading="w.layout"
    :close="w.close"
    @close="emit('close')"
  >
    <p class="muted">{{ w.layoutHint }}</p>
    <Pictures
      v-slot="{ choice }"
      :label="w.layout"
      :choices="choices"
      :chosen="note.layout ?? ''"
      :others="w.otherWords"
      @pick="(id) => emit('pick', id as NoteEl['layout'])"
    >
      <SmallSlide :note="choice.note" :theme="theme" :url-of="urlOf" :w="w" />
    </Pictures>
  </DialogBox>
</template>
