<script setup lang="ts">
import {
  computed,
  nextTick,
  onBeforeUnmount,
  onMounted,
  useTemplateRef,
  watch,
} from "vue";
import ChartFigure from "./ChartFigure.vue";
import { type Chart } from "./figures";
import { fitSize, MIN_WORDS } from "./fit";
import FlowFigure from "./FlowFigure.vue";
import type { Words } from "./i18n";
import GalleryFigure from "./GalleryFigure.vue";
import Icon from "./Icon.vue";
import { hasFigure, isGallery, picturesIn, shownAs, SIZES } from "./layouts";
import { picturesOf, type NoteEl } from "./model";
import NoteImage from "./NoteImage.vue";
import PhotoBox from "./PhotoBox.vue";
import PointsFigure from "./PointsFigure.vue";
import ShapeFigure from "./ShapeFigure.vue";
import SlideText from "./SlideText.vue";
import { columnStyle, paintOf, tonesOf, type Theme } from "./themes";
import type { UrlOf } from "./useImages";

/** What a note says, in its layout, as large as it fits. */
const props = defineProps<{
  note: NoteEl;
  theme: Theme;
  /** Of an image, as NoteImage has it. */
  urlOf: UrlOf;
  width: number;
  height: number;
  canEdit: boolean;
  /** The points of its image can be moved. */
  move?: boolean;
  /** Its image is beside this, not in it. */
  apart?: boolean;
  w: Words;
}>();
const emit = defineEmits<{
  tick: [n: number, done: boolean];
  page: [id: string];
  link: [url: string];
  noImage: [id: string];
  /** A point of its image, by the line of its words. */
  point: [line: number, at: [number, number]];
  /** Whether one has to scroll to read it all. */
  long: [is: boolean];
}>();

const shown = computed(() => shownAs(props.note));
const layout = computed(() => shown.value.layout);
const parts = computed(() => shown.value.parts);
const figure = computed(() => parts.value.figure);
/** Beside an image, less room is left at the edges. */
const narrow = computed(() => props.width < (props.apart ? 760 : 600));
const pictures = computed(() => picturesOf(props.note));
const placed = computed(() => picturesIn(props.note));
const url = computed(() =>
  props.note.image ? props.urlOf(props.note.image) : undefined,
);
/** Whether the first image is among the words, or beside them. */
const pictured = computed(
  () =>
    !!props.note.image &&
    !props.apart &&
    !isGallery(layout.value) &&
    layout.value !== "people",
);
/** The icon and the image, each beside the words or among them. */
const beside = computed(() => {
  const is = layout.value;
  if (is === "title" && props.note.icon) return "icon";
  if (["image", "cover", "points"].includes(is)) return "image";
  return is === "title" && pictured.value ? "image" : "";
});
const paint = computed(() =>
  paintOf(props.theme, props.note.color, layout.value),
);
const tones = (n: number) => tonesOf(paint.value, n);
const columns = computed(() => {
  if (!parts.value.columns) return [];
  const p = paint.value;
  return [columnStyle(p.first, p.firstInk), columnStyle(p.second, p.secondInk)];
});
const text = computed(() => ({
  canEdit: props.canEdit,
  w: props.w,
  onTick: (n: number, done: boolean) => emit("tick", n, done),
  onPage: (id: string) => emit("page", id),
  onLink: (url: string) => emit("link", url),
}));

const root = useTemplateRef<HTMLElement>("root");
const MAY_BE_WIDE =
  ".office-text, .text-table, pre, .figure:not(.f-flow), .f-name, .f-under";
/** Set on the element, not by Vue: it is tried several times in one go. */
function settle() {
  const el = root.value;
  if (!el) return;
  const { words, lead } = SIZES[props.theme.size][layout.value];
  const wide = [...el.querySelectorAll(MAY_BE_WIDE)];
  const set = (px: number) => {
    const p = (px - MIN_WORDS) / (words - MIN_WORDS);
    el.style.fontSize = `${px}px`;
    el.style.setProperty(
      "--lead-size",
      `${lead[0] + (lead[1] - lead[0]) * p}px`,
    );
  };
  const narrow = () => wide.every((x) => x.scrollWidth <= x.clientWidth + 1);
  const fits = (px: number) => {
    set(px);
    return el.offsetHeight <= props.height && narrow();
  };
  el.classList.add("whole-words");
  set(fitSize(fits, MIN_WORDS, words));
  if (!narrow()) el.classList.remove("whole-words");
  // A table that is still too wide is scrolled, by the keys too.
  for (const t of el.querySelectorAll<HTMLElement>(".text-table"))
    if (t.scrollWidth > t.clientWidth + 1) t.tabIndex = 0;
    else t.removeAttribute("tabindex");
  emit("long", el.offsetHeight > props.height);
}
watch(
  () => [
    props.note.text,
    props.note.icon,
    layout.value,
    props.theme,
    pictures.value.map((p) => `${p.image} ${props.urlOf(p.image)}`).join(),
    props.width,
    props.height,
  ],
  () => void nextTick(settle),
);
/** The same keys would else go to the next thing. */
const scrolls = (e: KeyboardEvent) =>
  /^Arrow(Left|Right)$/.test(e.key) &&
  (e.target as Element).matches(".text-table") &&
  e.stopPropagation();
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
    :class="[
      `as-${layout || 'plain'}`,
      { drawn: hasFigure(layout) },
      `in-${theme.notes}`,
      { narrow },
    ]"
    :style="{ '--room': `${height}px` }"
    @load.capture="settle"
    @keydown="scrolls"
  >
    <span
      v-if="layout === 'number'"
      class="area"
      :class="{ whole: parts.share === undefined }"
      aria-hidden="true"
      :style="{ '--share': (parts.share ?? 100) / 100 }"
    />
    <div v-if="parts.columns" class="columns">
      <template v-for="(c, i) in parts.columns" :key="i">
        <div v-if="i && layout === 'before'" class="gain">
          <SlideText v-if="parts.gain" :part="parts.gain" v-bind="text" />
          <svg
            v-if="!parts.gain?.text.includes('→')"
            viewBox="0 0 64 24"
            aria-hidden="true"
          >
            <path d="M2 12h58M50 2l10 10-10 10" />
          </svg>
        </div>
        <div class="column" :style="columns[i]">
          <Icon
            v-if="layout === 'ledger'"
            class="sign"
            :name="i ? 'minus' : 'plus'"
          />
          <SlideText :part="c" v-bind="text" />
        </div>
      </template>
    </div>
    <div v-if="layout === 'gauge'" class="gauge" aria-hidden="true">
      <svg viewBox="0 0 100 54">
        <path class="track" d="M7 50a43 43 0 0 1 86 0" />
        <path
          v-if="parts.share"
          class="done"
          pathLength="100"
          :stroke-dasharray="`${parts.share} 200`"
          d="M7 50a43 43 0 0 1 86 0"
        />
      </svg>
    </div>
    <div
      v-if="
        !parts.columns ||
        parts.under ||
        note.icon ||
        pictured ||
        placed.others.length
      "
      class="words"
      :style="
        layout === 'callout' ? columnStyle(paint.area, paint.ink) : undefined
      "
    >
      <span v-if="layout === 'quote'" class="says" aria-hidden="true"
        ><span>“</span></span
      >
      <NoteImage
        v-if="pictured && beside !== 'image'"
        :alt="note.imageAlt"
        :url="url"
        :can-edit="canEdit"
        :w="w"
        @take-off="emit('noImage', note.image!)"
      />
      <Icon
        v-if="(note.icon && beside !== 'icon') || layout === 'callout'"
        class="mark"
        :name="note.icon || 'risk'"
      />
      <SlideText
        v-if="parts.lead"
        class="lead"
        :part="parts.lead"
        v-bind="text"
      />
      <SlideText
        v-if="parts.rest?.text.trim()"
        class="rest"
        :part="parts.rest"
        v-bind="text"
      />
      <ChartFigure
        v-if="figure && 'chart' in figure"
        :data="figure.chart"
        :chart="layout as Chart"
        :tones="tones"
        :narrow="narrow"
        :w="w"
      />
      <ShapeFigure
        v-else-if="figure && 'items' in figure"
        :items="figure.items"
        :axes="figure.axes"
        :shape="layout as InstanceType<typeof ShapeFigure>['$props']['shape']"
        :paint="paint"
        :tones="tones"
        :narrow="narrow"
        :text="text"
        :faces="placed.faces"
        :url-of="urlOf"
      />
      <GalleryFigure
        v-else-if="figure && 'captions' in figure && isGallery(layout)"
        :pictures="pictures"
        :captions="figure.captions"
        :shape="layout"
        :fit="note.imageFit"
        :url-of="urlOf"
        :narrow="narrow"
        :text="text"
        :w="w"
        @no-image="(id) => emit('noImage', id)"
      />
      <FlowFigure
        v-else-if="figure && 'flow' in figure"
        :flow="figure.flow"
        :width="width - (narrow ? 48 : 144)"
        :height="height * 0.68"
        @drawn="settle"
      />
      <SlideText
        v-else-if="figure && 'table' in figure"
        class="figure f-table"
        :part="figure.table"
        v-bind="text"
      />
      <ol v-else-if="figure && 'points' in figure" class="figure f-points">
        <li v-for="(p, i) in figure.points" :key="i">
          <span class="f-disc" aria-hidden="true">{{ i + 1 }}</span>
          <div>
            <SlideText class="f-name" :part="p.head" v-bind="text" />
            <SlideText v-if="p.rest" :part="p.rest" v-bind="text" />
          </div>
        </li>
      </ol>
      <SlideText
        v-if="parts.under"
        class="rest"
        :part="parts.under"
        v-bind="text"
      />
      <ul v-if="placed.others.length" class="more-pictures">
        <li v-for="p in placed.others" :key="p.image">
          <NoteImage
            :alt="p.alt"
            :url="urlOf(p.image)"
            :can-edit="canEdit"
            :w="w"
            @take-off="emit('noImage', p.image)"
          />
        </li>
      </ul>
      <p v-if="!note.text.trim() && !pictures.length" class="muted">
        {{ w.noteEmpty }}
      </p>
    </div>
    <div v-if="figure && 'points' in figure && !apart" class="beside f-image">
      <PointsFigure
        :note="note"
        :url="url"
        :points="figure.points"
        :width="narrow ? width - 48 : width * 0.56 - 48"
        :height="narrow ? height * 0.42 : height - 96"
        :move="!!move"
        :can-edit="canEdit"
        :w="w"
        @point="(line, at) => emit('point', line, at)"
        @no-image="emit('noImage', note.image!)"
      />
    </div>
    <div
      v-else-if="
        layout === 'title' && (beside === 'icon' || !(beside || apart))
      "
      class="beside"
      :class="beside || 'bare'"
    >
      <Icon v-if="beside" class="mark" :name="note.icon || 'icon'" />
    </div>
    <PhotoBox
      v-else-if="beside === 'image' && !apart && !figure"
      class="beside image"
      :alt="note.imageAlt"
      :url="url"
      :fit="note.imageFit || (layout === 'cover' ? 'fill' : '')"
      :focus="note.imageFocus"
      :can-edit="canEdit"
      :w="w"
      @take-off="emit('noImage', note.image!)"
    />
  </div>
</template>
