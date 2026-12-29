<script setup lang="ts">
import { useTemplateRef } from "vue";
import DropDown from "./DropDown.vue";
import Icon from "./Icon.vue";
import type { Words } from "./i18n";
import type { NoteEl } from "./model";
import { IMAGE_TYPES } from "./useImages";

/** Puts an image in a note, or does something with the one it has. */
defineProps<{ note: NoteEl; w: Words }>();
const emit = defineEmits<{
  files: [files: File[]];
  arrange: [];
  describe: [];
  takeOff: [];
}>();
const field = useTemplateRef<HTMLInputElement>("field");
function pick(what: string) {
  if (what === "arrange") emit("arrange");
  else if (what === "describe") emit("describe");
  else if (what === "off") emit("takeOff");
  else field.value?.click();
}
function picked() {
  const files = [...(field.value!.files ?? [])];
  field.value!.value = "";
  emit("files", files);
}
</script>

<template>
  <DropDown
    v-if="note.image"
    class="square"
    :label="w.image"
    :choices="[
      { id: 'arrange', label: w.arrangeImage },
      { id: 'describe', label: w.describeImage },
      { id: 'replace', label: w.replaceImage },
      { id: 'off', label: w.takeOffImage },
    ]"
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
    @click="field?.click()"
  >
    <Icon name="image" />
  </button>
  <input
    ref="field"
    type="file"
    hidden
    :accept="IMAGE_TYPES.join()"
    :aria-label="w.addImage"
    @change="picked"
  />
</template>
