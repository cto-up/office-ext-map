<script setup lang="ts">
import type { Words } from "./i18n";
import { COLORS, type Color } from "./model";

defineProps<{
  color: Color | "";
  /** It may have no colour. */
  none?: boolean;
  w: Words;
}>();
const emit = defineEmits<{ pick: [color: Color | ""] }>();
</script>

<template>
  <!-- A press leaves the focus where it is: in the note being written. -->
  <div class="colors" role="group" :aria-label="w.color" @mousedown.prevent>
    <button
      v-for="c in none ? (['', ...COLORS] as const) : COLORS"
      :key="c"
      type="button"
      :aria-label="c ? w.colors[c] : w.noColor"
      :title="c ? w.colors[c] : w.noColor"
      :aria-pressed="c === color"
      @click="emit('pick', c)"
    >
      <span class="swatch" :class="c ? `c-${c}` : 'none'" />
    </button>
  </div>
</template>
