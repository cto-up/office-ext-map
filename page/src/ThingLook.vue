<script setup lang="ts">
import { computed } from "vue";
import Colors from "./Colors.vue";
import DropDown from "./DropDown.vue";
import Icon from "./Icon.vue";
import type { Words } from "./i18n";
import { NOTE_ICONS, type GroupEl, type Look, type NoteEl } from "./model";

/** How a note or a group looks: its icon and its colour. */
const props = defineProps<{ thing: NoteEl | GroupEl; w: Words }>();
const emit = defineEmits<{
  look: [fields: Look];
}>();
const icons = computed(() =>
  NOTE_ICONS.map((id) => ({
    id,
    label: props.w.icons[id],
    icon: id,
    on: id === props.thing.icon,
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
    @pick="(id) => emit('look', { icon: id as Look['icon'] })"
  >
    <Icon :name="thing.icon || 'icon'" />
  </DropDown>
  <Colors
    :color="thing.color ?? ''"
    :none="thing.type === 'group'"
    :w="w"
    @pick="(color) => emit('look', { color })"
  />
</template>
