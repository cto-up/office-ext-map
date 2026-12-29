<script setup lang="ts" generic="C extends Picture">
import { useTemplateRef } from "vue";
import Icon from "./Icon.vue";

/** Choices that are pictures, one of which is on: a group of radio buttons.
 * The arrow keys go from one to the next; Space and Enter choose. */
export interface Picture {
  id: string;
  label: string;
  hint?: string;
  /** Why it cannot be chosen. */
  off?: string;
}
const props = defineProps<{ label: string; choices: C[]; chosen: string }>();
const emit = defineEmits<{ pick: [id: string] }>();
const root = useTemplateRef<HTMLElement>("root");
const pick = (c: Picture) =>
  !c.off && c.id !== props.chosen && emit("pick", c.id);
const STEPS: Record<string, number> = {
  ArrowRight: 1,
  ArrowDown: 1,
  ArrowLeft: -1,
  ArrowUp: -1,
};
function key(e: KeyboardEvent) {
  const by = STEPS[e.key];
  if (!by) return;
  e.preventDefault();
  const all = [
    ...root.value!.querySelectorAll<HTMLElement>('[role="radio"]'),
  ];
  const at = all.indexOf(document.activeElement as HTMLElement);
  all[(at + by + all.length) % all.length]!.focus();
}
</script>

<template>
  <div
    ref="root"
    class="pictures"
    role="radiogroup"
    :aria-label="label"
    @keydown="key"
  >
    <div v-for="c in choices" :key="c.id" class="choice">
      <button
        type="button"
        role="radio"
        :aria-checked="c.id === chosen"
        :aria-disabled="!!c.off || undefined"
        :aria-label="c.label"
        :aria-describedby="
          c.off || c.hint ? `about-${c.id || 'none'}` : undefined
        "
        :tabindex="c.id === chosen ? 0 : -1"
        :autofocus="c.id === chosen"
        @click="pick(c)"
      >
        <span v-if="c.off" :id="`about-${c.id || 'none'}`" class="off small">{{
          c.off
        }}</span>
        <slot v-else :choice="c" />
        <span class="named" aria-hidden="true">
          <Icon v-if="c.id === chosen" name="done" />{{ c.label }}
        </span>
      </button>
      <span
        v-if="c.hint && !c.off"
        :id="`about-${c.id || 'none'}`"
        class="muted small"
        >{{ c.hint }}</span
      >
      <slot name="more" :choice="c" />
    </div>
    <slot name="last" />
  </div>
</template>
