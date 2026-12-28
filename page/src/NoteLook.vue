<script setup lang="ts">
import { computed } from "vue";
import Colors from "./Colors.vue";
import DropDown from "./DropDown.vue";
import Icon from "./Icon.vue";
import type { Words } from "./i18n";
import { NOTE_ICONS, type NoteEl } from "./model";

/** How a note looks: its icon and its colour. */
const props = defineProps<{ note: NoteEl; w: Words }>();
const emit = defineEmits<{
  look: [fields: Partial<Pick<NoteEl, "color" | "icon">>];
}>();
const icons = computed(() =>
  NOTE_ICONS.map((id) => ({
    id,
    label: props.w.icons[id],
    icon: id,
    on: id === props.note.icon,
  })),
);
</script>

<template>
  <DropDown
    class="square"
    :label="w.icon"
    :choices="icons"
    :find="w.findIcon"
    :none="w.noIcon"
    @pick="(id) => emit('look', { icon: id as NoteEl['icon'] })"
  >
    <Icon :name="note.icon || 'icon'" />
  </DropDown>
  <Colors
    :color="note.color"
    :w="w"
    @pick="(color) => emit('look', { color })"
  />
</template>
