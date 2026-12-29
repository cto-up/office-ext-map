<script setup lang="ts">
import { computed } from "vue";
import DialogBox from "./DialogBox.vue";
import type { Words } from "./i18n";
import { hasNoSide, isFramed, isGallery, shownAs, sideOf } from "./layouts";
import {
  IMAGE_FITS,
  IMAGE_SIDES,
  IMAGE_SIZES,
  type Arranged,
  type NoteEl,
} from "./model";
import MovePoint from "./MovePoint.vue";
import NoteImage from "./NoteImage.vue";
import SmallSlide from "./SmallSlide.vue";
import type { Theme } from "./themes";
import type { UrlOf } from "./useImages";

/** Where the image of a note is on its slide, how large, and what of it stays
 * in view. */
const props = defineProps<{
  note: NoteEl;
  theme: Theme;
  /** Of an image, as NoteImage has it. */
  urlOf: UrlOf;
  w: Words;
}>();
const emit = defineEmits<{ close: []; arrange: [fields: Arranged] }>();

const layout = computed(() => shownAs(props.note).layout);
/** What can be chosen for this note, as it is now. */
const choices = computed(() => {
  const { note, w } = props;
  const all = [];
  if (!hasNoSide(layout.value) && note.text.trim())
    all.push({
      field: "imageAt" as const,
      label: w.imageAt,
      names: w.imageSides,
      ids: ["", ...IMAGE_SIDES] as const,
      now: note.imageAt || "",
    });
  if (sideOf(note))
    all.push({
      field: "imageSize" as const,
      label: w.imageSize,
      names: w.imageSizes,
      ids: IMAGE_SIZES,
      now: note.imageSize || "half",
    });
  if (framed.value)
    all.push({
      field: "imageFit" as const,
      label: w.imageFit,
      names: w.imageFits,
      ids: ["", ...IMAGE_FITS] as const,
      now: note.imageFit || "",
    });
  return all;
});
/** The image of points is always whole. */
const framed = computed(
  () => layout.value !== "points" && isFramed(props.note),
);
const url = computed(() => props.urlOf(props.note.image!));
/** With several, each is cut around its middle. */
const focused = computed(
  () =>
    framed.value &&
    !!url.value &&
    !isGallery(layout.value) &&
    props.note.imageFit !== "whole",
);
const focus = computed(
  (): [number, number] => props.note.imageFocus ?? [50, 50],
);
const nameOf = (names: object, id: string) =>
  (names as Record<string, string>)[id];
const choose = (field: keyof Arranged, id: string) =>
  emit("arrange", { [field]: id });
</script>

<template>
  <DialogBox
    class="wide making arranging"
    :heading="w.arrangeTitle"
    :close="w.close"
    @close="emit('close')"
  >
    <div class="make">
      <div class="notes" role="group" :aria-label="w.arrangeSlide">
        <SmallSlide :note="note" :theme="theme" :url-of="urlOf" :w="w" />
      </div>
      <div class="options">
        <fieldset v-for="c in choices" :key="c.field">
          <legend>{{ c.label }}</legend>
          <div class="chips">
            <label v-for="id in c.ids" :key="id">
              <input
                type="radio"
                :name="c.field"
                :value="id"
                :checked="c.now === id"
                @change="choose(c.field, id)"
              /><span>{{ nameOf(c.names, id) }}</span>
            </label>
          </div>
          <p v-if="c.field === 'imageAt'" class="muted small">
            {{ w.imageAtHint }}
          </p>
        </fieldset>
        <fieldset v-if="focused">
          <legend>{{ w.imageFocus }}</legend>
          <div class="focus">
            <NoteImage
              :alt="note.imageAlt"
              :url="url"
              :can-edit="false"
              :w="w"
            />
            <MovePoint
              class="eye"
              :at="focus"
              move
              :label="w.imageFocusAt(...focus)"
              @moved="(at) => emit('arrange', { imageFocus: at })"
            />
          </div>
          <p class="muted small">{{ w.imageFocusHint }}</p>
        </fieldset>
      </div>
    </div>
  </DialogBox>
</template>
