<script setup lang="ts">
import type { Words } from "./i18n";
import { COLORS, type Color } from "./model";

defineProps<{ color: Color; w: Words }>();
const emit = defineEmits<{ pick: [color: Color] }>();
</script>

<template>
  <!-- A press leaves the focus where it is: in the note being written. -->
  <div class="colors" role="group" :aria-label="w.color" @mousedown.prevent>
    <button
      v-for="c in COLORS"
      :key="c"
      type="button"
      :aria-label="w.colors[c]"
      :title="w.colors[c]"
      :aria-pressed="c === color"
      @click="emit('pick', c)"
    >
      <span class="swatch" :class="`c-${c}`" />
    </button>
  </div>
</template>
