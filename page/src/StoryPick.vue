<script setup lang="ts">
import DialogBox from "./DialogBox.vue";
import Icon from "./Icon.vue";
import type { Words } from "./i18n";
import type { StoryEl } from "./model";

/** Which story of a map to tell, on the way into it. */
defineProps<{ map: string; stories: StoryEl[]; w: Words }>();
const emit = defineEmits<{
  close: [];
  /** Empty, to follow the arrows. */
  pick: [story: string];
}>();
</script>

<template>
  <DialogBox
    :heading="w.whichStory(map)"
    :close="w.close"
    @close="emit('close')"
  >
    <ul class="found" :aria-label="w.stories">
      <li v-for="(s, i) in stories" :key="s.id">
        <button
          type="button"
          class="row"
          :autofocus="i === 0"
          @click="emit('pick', s.id)"
        >
          <Icon name="play" />
          <span class="grow">
            <span class="said" dir="auto">{{ s.name }}</span>
            <span class="muted small">{{ w.steps(s.steps.length) }}</span>
          </span>
        </button>
      </li>
      <li>
        <button type="button" class="row" @click="emit('pick', '')">
          <Icon name="arrow" />
          <span class="grow said">{{ w.followArrows }}</span>
        </button>
      </li>
    </ul>
  </DialogBox>
</template>
