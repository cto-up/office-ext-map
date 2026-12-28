<script setup lang="ts">
import { computed, onMounted, ref, useTemplateRef } from "vue";
import DialogBox from "./DialogBox.vue";
import Formats from "./Formats.vue";
import type { Words } from "./i18n";
import { chars, LIMIT } from "./model";
import { format, formatKeys } from "./writing";

/** One name or text to write: of a map, a group, a note. */
const props = defineProps<{
  heading: string;
  label: string;
  value?: string;
  long?: boolean;
  /** An empty one says something: a group without a name. */
  optional?: boolean;
  action: string;
  refused?: string;
  busy?: boolean;
  w: Words;
}>();
const emit = defineEmits<{ close: []; done: [text: string] }>();
const text = ref(props.value ?? "");
const field = useTemplateRef<HTMLInputElement | HTMLTextAreaElement>("field");
onMounted(() => {
  field.value?.focus();
  field.value?.select();
});
const wrong = computed(() => {
  const n = chars(text.value.trim());
  if (n > (props.long ? LIMIT.note : LIMIT.name))
    return props.long ? props.w.tooMany.note(n) : props.w.tooMany.name(n);
  return props.refused ?? "";
});
const ready = computed(() => !!props.optional || !!text.value.trim());
function done() {
  if (ready.value && !props.busy) emit("done", text.value.trim());
}
</script>

<template>
  <DialogBox :heading="heading" :close="w.close" @close="emit('close')">
    <Formats
      v-if="long"
      :w="w"
      @pick="(what) => format(field as HTMLTextAreaElement, what)"
    />
    <label class="field">
      <span>{{ label }}</span>
      <textarea
        v-if="long"
        ref="field"
        v-model="text"
        rows="8"
        dir="auto"
        @keydown="formatKeys($event)"
        :aria-invalid="!!wrong || undefined"
        aria-describedby="wrong"
      />
      <input
        v-else
        ref="field"
        v-model="text"
        type="text"
        dir="auto"
        :aria-invalid="!!wrong || undefined"
        aria-describedby="wrong"
        @keydown.enter.prevent="done"
      />
    </label>
    <p id="wrong" class="wrong" role="alert">{{ wrong }}</p>
    <footer>
      <button type="button" class="quiet" @click="emit('close')">
        {{ w.cancel }}
      </button>
      <button
        type="button"
        class="main"
        :disabled="!ready || busy"
        @click="done"
      >
        {{ action }}
      </button>
    </footer>
  </DialogBox>
</template>
