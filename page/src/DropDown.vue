<script setup lang="ts">
import { nextTick, onBeforeUnmount, onMounted, ref, useTemplateRef } from "vue";
import Icon, { type IconName } from "./Icon.vue";

export interface Choice {
  id: string;
  label: string;
  hint?: string;
  icon?: IconName;
  danger?: boolean;
  /** Set for one of several: whether it is the one. */
  on?: boolean;
}
const props = defineProps<{
  choices: Choice[];
  label?: string;
  end?: boolean;
  /** Several may be on: it stays open while one ticks. */
  many?: boolean;
  /** Opens upwards. */
  up?: boolean;
  /** Without a button: open from the start, until something is picked. */
  now?: boolean;
}>();
const emit = defineEmits<{ pick: [id: string]; close: [back: boolean] }>();
defineOptions({ inheritAttrs: false });

const open = ref(false);
const root = useTemplateRef<HTMLElement>("root");
const button = useTemplateRef<HTMLButtonElement>("button");
const items = () => [
  ...(root.value?.querySelectorAll<HTMLElement>("[role^=menuitem]") ?? []),
];
const outside = (e: Event) => {
  if (!root.value?.contains(e.target as Node)) close(false);
};
async function show(last = false) {
  open.value = true;
  document.addEventListener("pointerdown", outside, true);
  await nextTick();
  items()
    .at(last ? -1 : 0)
    ?.focus();
}
function close(back = true) {
  if (!open.value) return;
  open.value = false;
  document.removeEventListener("pointerdown", outside, true);
  if (back) button.value?.focus();
  emit("close", back);
}
onMounted(() => props.now && void show());
onBeforeUnmount(() => close(false));

function key(e: KeyboardEvent) {
  if (!open.value) return;
  const all = items();
  const at = all.indexOf(document.activeElement as HTMLElement);
  const to = {
    ArrowDown: at + 1,
    ArrowUp: at - 1 + all.length,
    Home: 0,
    End: all.length - 1,
  }[e.key];
  if (to !== undefined) all[to % all.length]?.focus();
  else if (e.key === "Escape") close();
  else if (e.key === "Tab") return close(false);
  else return;
  e.preventDefault();
  e.stopPropagation();
}
function pick(id: string) {
  if (!props.many) close(!props.now);
  emit("pick", id);
}
</script>

<template>
  <div ref="root" class="drop" @keydown="key">
    <button
      v-if="!now"
      ref="button"
      type="button"
      v-bind="$attrs"
      aria-haspopup="menu"
      :aria-expanded="open"
      :aria-label="label"
      :title="label"
      @click="open ? close() : show()"
      @keydown.down.prevent.stop="!open && show()"
    >
      <slot><Icon name="more" /></slot>
    </button>
    <div
      v-if="open"
      role="menu"
      class="menu"
      :class="{ end, up }"
      :aria-label="now ? label : undefined"
    >
      <button
        v-for="c in choices"
        :key="c.id"
        type="button"
        :role="
          c.on === undefined
            ? 'menuitem'
            : many
              ? 'menuitemcheckbox'
              : 'menuitemradio'
        "
        :aria-checked="c.on"
        tabindex="-1"
        :class="{ danger: c.danger, on: c.on }"
        @click="pick(c.id)"
      >
        <Icon v-if="c.icon" :name="c.icon" />
        <span>
          <span class="said" dir="auto">{{ c.label }}</span>
          <span v-if="c.hint" class="muted small">{{ c.hint }}</span>
        </span>
      </button>
    </div>
  </div>
</template>
