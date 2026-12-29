<script setup lang="ts">
import {
  computed,
  nextTick,
  onBeforeUnmount,
  onMounted,
  ref,
  useTemplateRef,
  watch,
} from "vue";
import { fitSize, MIN_WORDS } from "./fit";
import type { Words } from "./i18n";
import Icon from "./Icon.vue";
import { shownAs, SIZES } from "./layouts";
import type { NoteEl } from "./model";
import NoteImage from "./NoteImage.vue";
import SlideText from "./SlideText.vue";

/** What a note says, in its layout, as large as it fits. */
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

const shown = computed(() => shownAs(props.note));
const layout = computed(() => shown.value.layout);
const parts = computed(() => shown.value.parts);
/** The icon and the image, each beside the words or among them. */
const beside = computed(() => {
  const { icon, image } = props.note;
  if (layout.value === "image") return "image";
  return layout.value === "title" ? (icon ? "icon" : image && "image") : "";
});
const text = computed(() => ({
  canEdit: props.canEdit,
  w: props.w,
  onTick: (n: number, done: boolean) => emit("tick", n, done),
  onPage: (id: string) => emit("page", id),
  onLink: (url: string) => emit("link", url),
}));

const root = useTemplateRef<HTMLElement>("root");
const MAY_BE_WIDE = ".words, .column, .office-text, .text-table, pre";
/** Set on the element, not by Vue: it is tried several times in one go. */
function settle() {
  const el = root.value;
  if (!el) return;
  const { words, lead } = SIZES[layout.value];
  const wide = [...el.querySelectorAll(MAY_BE_WIDE)];
  const set = (px: number) => {
    const p = (px - MIN_WORDS) / (words - MIN_WORDS);
    el.style.fontSize = `${px}px`;
    el.style.setProperty("--lead", `${lead[0] + (lead[1] - lead[0]) * p}px`);
  };
  const fits = (px: number) => {
    set(px);
    return (
      el.offsetHeight <= props.height &&
      wide.every((x) => x.scrollWidth <= x.clientWidth + 1)
    );
  };
  el.classList.add("measured");
  const px = fitSize(fits, MIN_WORDS, words);
  el.classList.remove("measured");
  set(px);
  emit("long", el.offsetHeight > props.height);
}
watch(
  () => [
    props.note.text,
    props.note.icon,
    props.note.image,
    layout.value,
    props.url,
    props.width,
    props.height,
  ],
  () => void nextTick(settle),
);
/** Whether an image fills its place with little of it cut off. */
const fills = ref(false);
function loaded(e: Event) {
  const img = e.target as HTMLImageElement;
  const at = img.closest(".beside");
  if (at) {
    const [a, b] = [
      img.naturalWidth / img.naturalHeight,
      at.clientWidth / at.clientHeight,
    ];
    fills.value = Math.min(a, b) / Math.max(a, b) > 0.8;
  }
  settle();
}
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
    :class="[`as-${layout || 'plain'}`, { narrow: width < 600 }]"
    :style="{ '--room': `${height}px` }"
    @load.capture="loaded"
  >
    <span
      v-if="layout === 'number'"
      class="area"
      aria-hidden="true"
      :style="{ width: `${parts.share ?? 100}%` }"
    />
    <div v-if="parts.columns" class="columns">
      <SlideText
        v-for="(c, i) in parts.columns"
        :key="i"
        class="column"
        :part="c"
        v-bind="text"
      />
    </div>
    <div v-if="!parts.columns || parts.under || note.icon || note.image" class="words">
      <span v-if="layout === 'quote'" class="says" aria-hidden="true"
        ><span>“</span></span
      >
      <NoteImage
        v-if="note.image && beside !== 'image'"
        :note="note"
        :url="url"
        :can-edit="canEdit"
        :w="w"
        @take-off="emit('noImage')"
      />
      <Icon v-if="note.icon && beside !== 'icon'" class="mark" :name="note.icon" />
      <SlideText v-if="parts.lead" class="lead" :part="parts.lead" v-bind="text" />
      <SlideText
        v-if="parts.rest?.text.trim()"
        class="rest"
        :part="parts.rest"
        v-bind="text"
      />
      <SlideText
        v-if="parts.under"
        class="rest"
        :part="parts.under"
        v-bind="text"
      />
      <p v-if="!note.text.trim() && !note.image" class="muted">
        {{ w.noteEmpty }}
      </p>
    </div>
    <div
      v-if="layout === 'title' || layout === 'image'"
      class="beside"
      :class="{ bare: !beside, fills }"
    >
      <Icon v-if="beside === 'icon'" class="mark" :name="note.icon || 'icon'" />
      <NoteImage
        v-else-if="beside"
        :note="note"
        :url="url"
        :can-edit="canEdit"
        :w="w"
        @take-off="emit('noImage')"
      />
    </div>
  </div>
</template>
