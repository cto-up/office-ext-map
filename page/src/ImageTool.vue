<script setup lang="ts">
import { computed, useTemplateRef } from "vue";
import DropDown from "./DropDown.vue";
import Icon from "./Icon.vue";
import type { Words } from "./i18n";
import { canArrange } from "./layouts";
import { picturesOf, type NoteEl } from "./model";
import { IMAGE_TYPES } from "./useImages";

/** Puts an image in a note, or does something with the one it has. */
const props = defineProps<{ note: NoteEl; w: Words }>();
const emit = defineEmits<{
  files: [files: File[], how: "add" | ""];
  images: [];
  arrange: [];
  describe: [];
  takeOff: [];
}>();
const field = useTemplateRef<HTMLInputElement>("field");
const choices = computed(() => {
  const { note, w } = props;
  const several = picturesOf(note).length > 1;
  return [
    ...(several
      ? [{ id: "images", label: w.images }]
      : [{ id: "describe", label: w.describeImage }]),
    ...(canArrange(note) ? [{ id: "arrange", label: w.arrangeImage }] : []),
    { id: "add", label: w.addMoreImages },
    ...(several
      ? []
      : [
          { id: "replace", label: w.replaceImage },
          { id: "off", label: w.takeOffImage },
        ]),
  ];
});
let how: "add" | "" = "";
function pick(what: string) {
  if (what === "arrange") emit("arrange");
  else if (what === "describe") emit("describe");
  else if (what === "off") emit("takeOff");
  else if (what === "images") emit("images");
  else choose(what === "add" ? "add" : "");
}
function choose(as: "add" | "" = "") {
  how = as;
  const f = field.value!;
  // A note has one image to replace.
  f.multiple = as === "add" || !props.note.image;
  f.click();
}
function picked() {
  const files = [...(field.value!.files ?? [])];
  field.value!.value = "";
  emit("files", files, how);
}
</script>

<template>
  <DropDown
    v-if="note.image"
    class="square"
    :label="w.image"
    :choices="choices"
    @pick="pick"
  >
    <Icon name="image" />
  </DropDown>
  <button
    v-else
    type="button"
    class="square"
    :aria-label="w.addImage"
    :title="w.addImage"
    @click="choose()"
  >
    <Icon name="image" />
  </button>
  <input
    ref="field"
    type="file"
    multiple
    hidden
    :accept="IMAGE_TYPES.join()"
    :aria-label="w.addImage"
    @change="picked"
  />
</template>
