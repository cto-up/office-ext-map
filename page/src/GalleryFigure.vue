<script setup lang="ts">
import { computed } from "vue";
import type { Words } from "./i18n";
import type { ImageFit, Picture } from "./model";
import PhotoBox from "./PhotoBox.vue";
import type { Item } from "./reading";
import SlideText from "./SlideText.vue";
import type { UrlOf } from "./useImages";

/** All the images of a note, each with its caption: large ones that fill the
 * slide, or logos of one height. */
const props = defineProps<{
  pictures: Picture[];
  captions: Item[];
  shape: "gallery" | "logos";
  fit?: ImageFit | "";
  urlOf: UrlOf;
  narrow: boolean;
  /** What a text needs, and does. */
  text: Omit<InstanceType<typeof SlideText>["$props"], "part">;
  w: Words;
}>();
defineEmits<{ noImage: [id: string] }>();
const n = computed(() => props.pictures.length);
/** How many are in a row. Two rows of a gallery may not have as many. */
const across = computed(() => {
  if (props.shape === "logos") {
    if (props.narrow) return 2;
    return n.value < 5 ? n.value : n.value < 7 ? 3 : 4;
  }
  if (props.narrow) return n.value < 4 ? 1 : 2;
  return n.value === 4 ? 2 : Math.min(n.value, 3);
});
/** Of a gallery, sixths of a row: those of its last one fill it too. */
const SIXTHS = 6;
const spanOf = (i: number) => {
  if (props.shape === "logos") return 1;
  const last = n.value % across.value;
  return SIXTHS / (last && i >= n.value - last ? last : across.value);
};
</script>

<template>
  <ul
    class="figure"
    :class="`f-${shape}`"
    :style="{ '--columns': shape === 'logos' ? across : SIXTHS }"
  >
    <li
      v-for="(p, i) in pictures"
      :key="p.image"
      :style="{ '--span': spanOf(i) }"
    >
      <PhotoBox
        :alt="p.alt"
        :url="urlOf(p.image)"
        :fit="shape === 'logos' ? 'whole' : fit"
        :can-edit="text.canEdit"
        :w="w"
        @take-off="$emit('noImage', p.image)"
      />
      <div v-if="captions[i]" class="f-caption">
        <SlideText
          :class="{ 'f-name': captions[i].rest }"
          :part="captions[i].head"
          v-bind="text"
        />
        <SlideText
          v-if="captions[i].rest"
          :part="captions[i].rest"
          v-bind="text"
        />
      </div>
    </li>
  </ul>
</template>
