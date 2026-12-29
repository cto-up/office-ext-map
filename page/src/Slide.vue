<script setup lang="ts">
import {
  nextTick,
  onBeforeUnmount,
  onMounted,
  useTemplateRef,
  watch,
} from "vue";
import { fitSize, MAX_WORDS, MIN_WORDS } from "./fit";
import type { Words } from "./i18n";
import Icon from "./Icon.vue";
import type { NoteEl } from "./model";
import NoteImage from "./NoteImage.vue";
import TextView from "./TextView.vue";

/** What a note says, as large as it fits. */
const props = defineProps<{
  note: NoteEl;
  /** Of its image, as NoteImage has it. */
  url?: string | null;
  width: number;
  height: number;
  canEdit: boolean;
  w: Words;
}>();
const emit = defineEmits<{
  tick: [n: number, done: boolean];
  page: [id: string];
  link: [url: string];
  noImage: [];
  /** Whether one has to scroll to read it all. */
  long: [is: boolean];
}>();

const root = useTemplateRef<HTMLElement>("root");
const SCROLLS = ".words, .office-text, .text-table, pre";
/** Set on the element, not by Vue: it is tried several times in one go. */
function settle() {
  const el = root.value;
  if (!el) return;
  const wide = [...el.querySelectorAll(SCROLLS)];
  const fits = (px: number) => {
    el.style.fontSize = `${px}px`;
    return (
      el.offsetHeight <= props.height &&
      wide.every((x) => x.scrollWidth <= x.clientWidth + 1)
    );
  };
  el.classList.add("measured");
  const px = fitSize(fits, MIN_WORDS, MAX_WORDS);
  el.classList.remove("measured");
  el.style.fontSize = `${px}px`;
  emit("long", el.offsetHeight > props.height);
}
watch(
  () => [
    props.note.text,
    props.note.icon,
    props.note.image,
    props.url,
    props.width,
    props.height,
  ],
  () => void nextTick(settle),
);
onMounted(() => {
  settle();
  document.fonts?.addEventListener("loadingdone", settle);
});
onBeforeUnmount(() =>
  document.fonts?.removeEventListener("loadingdone", settle),
);
</script>

<template>
  <div
    ref="root"
    class="slide"
    :style="{ '--room': `${height}px` }"
    @load.capture="settle"
  >
    <div class="words">
      <NoteImage
        v-if="note.image"
        :note="note"
        :url="url"
        :can-edit="canEdit"
        :w="w"
        @take-off="emit('noImage')"
      />
      <Icon v-if="note.icon" class="mark" :name="note.icon" />
      <TextView
        v-if="note.text.trim()"
        :markdown="note.text"
        :tick="canEdit"
        :w="w"
        @page="(id) => emit('page', id)"
        @link="(url) => emit('link', url)"
        @tick="(n, done) => emit('tick', n, done)"
      />
      <p v-else-if="!note.image" class="muted">{{ w.noteEmpty }}</p>
    </div>
  </div>
</template>
