<script setup lang="ts">
import { computed } from "vue";
import Colors from "./Colors.vue";
import DropDown from "./DropDown.vue";
import Icon from "./Icon.vue";
import type { Words } from "./i18n";
import {
  ICON_THEMES,
  type GroupEl,
  type IconTheme,
  type Look,
  type NoteEl,
} from "./model";

/** How a note or a group looks: its icon and its colour. */
const props = defineProps<{ thing: NoteEl | GroupEl; w: Words }>();
const emit = defineEmits<{
  look: [fields: Look];
}>();
const icons = computed(() =>
  (Object.keys(ICON_THEMES) as IconTheme[]).flatMap((theme) =>
    ICON_THEMES[theme].map((id) => ({
      id,
      label: props.w.icons[id],
      icon: id,
      on: id === props.thing.icon,
      theme: props.w.themes[theme],
    })),
  ),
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
