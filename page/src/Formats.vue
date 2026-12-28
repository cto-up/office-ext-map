<script setup lang="ts">
import type { TextFormat } from "office-ext-sdk/text";
import Icon from "./Icon.vue";
import type { Words } from "./i18n";
import { FORMATS } from "./writing";

defineProps<{ w: Words }>();
const emit = defineEmits<{ pick: [format: TextFormat] }>();
</script>

<template>
  <!-- A press leaves the focus where it is: in the text being written. -->
  <div class="formats" role="group" :aria-label="w.format" @mousedown.prevent>
    <button
      v-for="f in FORMATS"
      :key="f"
      type="button"
      class="square"
      :aria-label="w.formats[f]"
      :title="w.formats[f]"
      @click="emit('pick', f)"
    >
      <Icon :name="f === 'list' ? 'outline' : f" />
    </button>
  </div>
</template>
