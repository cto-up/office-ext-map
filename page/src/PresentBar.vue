<script setup lang="ts">
import Icon from "./Icon.vue";
import type { Words } from "./i18n";

/** Under the map while it is presented: where the story is, and what moves it. */
defineProps<{
  title: string;
  at: { n: number; of: number; name: string; whole: boolean; into: boolean };
  /** The map whose story waits for the end of this one. */
  out: string;
  w: Words;
}>();
const emit = defineEmits<{
  back: [];
  next: [];
  whole: [];
  into: [];
  out: [];
  end: [];
}>();
</script>

<template>
  <div class="presenting" role="toolbar" :aria-label="w.present">
    <p class="said grow" dir="auto">{{ title }}</p>
    <button v-if="out" type="button" class="text out" @click="emit('out')">
      {{ w.goBack(out) }}
    </button>
    <button v-if="at.into" type="button" class="text" @click="emit('into')">
      {{ w.goIn }}
    </button>
    <p class="count" aria-hidden="true">{{ w.stepAt(at.n, at.of) }}</p>
    <p class="sr" role="status">
      {{ at.whole ? w.fit : `${w.stepAt(at.n, at.of)}, ${at.name}` }}
    </p>
    <button
      type="button"
      class="square"
      :aria-label="w.back"
      :title="w.back"
      @click="emit('back')"
    >
      <Icon name="before" />
    </button>
    <button
      type="button"
      class="square"
      :aria-label="w.next"
      :title="w.next"
      @click="emit('next')"
    >
      <Icon name="after" />
    </button>
    <button
      type="button"
      class="square"
      :aria-label="w.fit"
      :title="w.fit"
      :aria-pressed="at.whole"
      @click="emit('whole')"
    >
      <Icon name="fit" />
    </button>
    <button type="button" class="text" @click="emit('end')">{{ w.end }}</button>
  </div>
</template>
