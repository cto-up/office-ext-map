<script setup lang="ts">
import { computed } from "vue";
import DialogBox from "./DialogBox.vue";
import type { Words } from "./i18n";
import type { NoteEl } from "./model";
import Pictures from "./Pictures.vue";
import SmallSlide from "./SmallSlide.vue";
import { THEMES } from "./themes";

/** The themes, each drawn with a note of the map. */
const props = defineProps<{
  map: string;
  note: NoteEl;
  url?: string | null;
  chosen: string;
  w: Words;
}>();
const emit = defineEmits<{ close: []; pick: [theme: string] }>();
const choices = computed(() =>
  THEMES.map((theme) => {
    const [label, hint] = props.w.builtIn[theme.id] as [string, string];
    return { id: theme.id, label, hint, theme };
  }),
);
</script>

<template>
  <DialogBox
    class="wide"
    :heading="w.themeOf(map)"
    :close="w.close"
    @close="emit('close')"
  >
    <p class="muted">{{ w.themeHint }}</p>
    <Pictures
      v-slot="{ choice }"
      class="large"
      :label="w.theme"
      :choices="choices"
      :chosen="chosen"
      @pick="(id) => emit('pick', id)"
    >
      <SmallSlide :note="note" :theme="choice.theme" :url="url" :w="w" />
    </Pictures>
  </DialogBox>
</template>
