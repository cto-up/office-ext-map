<script setup lang="ts">
import type { Words } from "./i18n";
import type { NoteEl } from "./model";

/** The image of a note, whole. */
defineProps<{
  note: NoteEl;
  /** Null: Office no longer has it. Undefined: not read yet. */
  url?: string | null;
  canEdit: boolean;
  w: Words;
}>();
defineEmits<{ takeOff: [] }>();
</script>

<template>
  <div v-if="url === null" class="picture gone">
    <p>{{ w.imageGone }}</p>
    <button
      v-if="canEdit"
      type="button"
      class="text"
      @click.stop="$emit('takeOff')"
    >
      {{ w.takeOffImage }}
    </button>
  </div>
  <img
    v-else-if="url"
    class="picture"
    :src="url"
    :alt="note.imageAlt || w.image"
    decoding="async"
    draggable="false"
  />
  <div v-else class="picture" aria-hidden="true" />
</template>
