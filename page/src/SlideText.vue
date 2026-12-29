<script setup lang="ts">
import type { Words } from "./i18n";
import type { Part } from "./layouts";
import TextView from "./TextView.vue";

/** A part of a note's text. Its boxes are counted in the whole text. */
defineProps<{ part: Part; canEdit: boolean; w: Words }>();
const emit = defineEmits<{
  tick: [n: number, done: boolean];
  page: [id: string];
  link: [url: string];
}>();
</script>

<template>
  <div>
    <TextView
      :markdown="part.text"
      :tick="canEdit"
      :w="w"
      @page="(id) => emit('page', id)"
      @link="(url) => emit('link', url)"
      @tick="(n, done) => emit('tick', part.boxes + n, done)"
    />
  </div>
</template>
