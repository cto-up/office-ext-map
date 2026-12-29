<script setup lang="ts">
import { computed } from "vue";
import type { Words } from "./i18n";
import { shownAs, sideOf } from "./layouts";
import type { ImageSize, NoteEl } from "./model";
import PhotoBox from "./PhotoBox.vue";
import PointsFigure from "./PointsFigure.vue";
import Slide from "./Slide.vue";
import type { Theme } from "./themes";
import type { UrlOf } from "./useImages";

/** A note on a screen: its image on the side it was given, if any, and its
 * words in their layout in all the rest. */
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
  w: Words;
}>();
const emit = defineEmits<{
  tick: [n: number, done: boolean];
  page: [id: string];
  link: [url: string];
  noImage: [id: string];
  point: [line: number, at: [number, number]];
  long: [is: boolean];
}>();

/** Of the slide; above the words of a phone, which need more room. */
const SHARE: Record<ImageSize, number> = {
  third: 1 / 3,
  half: 0.5,
  most: 2 / 3,
};
const SHARE_ABOVE: Record<ImageSize, number> = {
  third: 0.24,
  half: 0.34,
  most: 0.46,
};
const phone = computed(() => props.width < 600);
const side = computed(() => {
  const at = sideOf(props.note);
  return at && phone.value ? (at === "bottom" ? at : "top") : at;
});
const across = computed(() => side.value === "left" || side.value === "right");
const share = computed(
  () => (phone.value ? SHARE_ABOVE : SHARE)[props.note.imageSize || "half"],
);
const photo = computed(() => ({
  width: across.value ? props.width * share.value : props.width,
  height: across.value ? props.height : props.height * share.value,
}));
const words = computed(() => ({
  width: across.value ? props.width - photo.value.width : props.width,
  height: across.value ? props.height : props.height - photo.value.height,
}));
const points = computed(() => {
  const { figure } = shownAs(props.note).parts;
  return figure && "points" in figure ? figure.points : null;
});
const text = computed(() => ({
  onTick: (n: number, done: boolean) => emit("tick", n, done),
  onPage: (id: string) => emit("page", id),
  onLink: (url: string) => emit("link", url),
  onLong: (is: boolean) => emit("long", is),
  onNoImage: (id: string) => emit("noImage", id),
}));
</script>

<template>
  <div v-if="side" class="split" :class="`at-${side}`">
    <div
      v-if="points"
      class="photo"
      :style="{ width: `${photo.width}px`, height: `${photo.height}px` }"
    >
      <PointsFigure
        :note="note"
        :url="urlOf(note.image!)"
        :points="points"
        :width="photo.width - 48"
        :height="photo.height - 48"
        :move="!!move"
        :can-edit="canEdit"
        :w="w"
        @point="(line, at) => emit('point', line, at)"
        @no-image="emit('noImage', note.image!)"
      />
    </div>
    <PhotoBox
      v-else
      :alt="note.imageAlt"
      :url="urlOf(note.image!)"
      :fit="note.imageFit"
      :focus="note.imageFocus"
      :can-edit="canEdit"
      :w="w"
      :style="{ width: `${photo.width}px`, height: `${photo.height}px` }"
      @take-off="emit('noImage', note.image!)"
    />
    <Slide
      :note="note"
      :theme="theme"
      :url-of="urlOf"
      :width="words.width"
      :height="words.height"
      :can-edit="canEdit"
      apart
      :w="w"
      v-bind="text"
    />
  </div>
  <Slide
    v-else
    :note="note"
    :theme="theme"
    :url-of="urlOf"
    :width="width"
    :height="height"
    :can-edit="canEdit"
    :move="move"
    :w="w"
    v-bind="text"
    @point="(line, at) => emit('point', line, at)"
  />
</template>
