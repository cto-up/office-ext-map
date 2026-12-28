<script setup lang="ts">
import DialogBox from "./DialogBox.vue";
import Icon from "./Icon.vue";
import type { Words } from "./i18n";
import type { StoryEl } from "./model";

defineProps<{ stories: StoryEl[]; w: Words }>();
const emit = defineEmits<{
  close: [];
  rename: [story: StoryEl];
  remove: [story: StoryEl];
}>();
</script>

<template>
  <DialogBox :heading="w.stories" :close="w.close" @close="emit('close')">
    <ul class="found" :aria-label="w.stories">
      <li v-for="s in stories" :key="s.id" class="story">
        <span class="grow">
          <span class="said" dir="auto">{{ s.name }}</span>
          <span class="muted small">{{ w.steps(s.steps.length) }}</span>
        </span>
        <button
          type="button"
          class="text"
          :aria-label="w.renameThis(s.name)"
          @click="emit('rename', s)"
        >
          {{ w.rename }}
        </button>
        <button
          type="button"
          class="square"
          :aria-label="w.deleteThis(s.name)"
          :title="w.deleteThis(s.name)"
          @click="emit('remove', s)"
        >
          <Icon name="bin" />
        </button>
      </li>
    </ul>
  </DialogBox>
</template>
