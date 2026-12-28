<script setup lang="ts">
import {
  computed,
  nextTick,
  onBeforeUnmount,
  onMounted,
  ref,
  useTemplateRef,
} from "vue";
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
  /** Many small ones, as pictures, with a field to find one by its name. */
  find?: string;
  /** The choice of none of them; it is picked as "". */
  none?: string;
}>();
const emit = defineEmits<{ pick: [id: string]; close: [back: boolean] }>();
defineOptions({ inheritAttrs: false });

const open = ref(false);
const sought = ref("");
const COLUMNS = 6;
const plain = (s: string) =>
  s.normalize("NFD").replace(/\p{M}/gu, "").toLowerCase();
const listed = computed(() =>
  props.choices.filter((c) => plain(c.label).includes(plain(sought.value))),
);
const root = useTemplateRef<HTMLElement>("root");
const menu = useTemplateRef<HTMLElement>("menu");
const field = useTemplateRef<HTMLInputElement>("field");
const button = useTemplateRef<HTMLButtonElement>("button");
const items = () => [
  ...(root.value?.querySelectorAll<HTMLElement>("[role^=menuitem]") ?? []),
];
const outside = (e: Event) => {
  if (!root.value?.contains(e.target as Node)) close(false);
};
async function show(last = false) {
  open.value = true;
  sought.value = "";
  document.addEventListener("pointerdown", outside, true);
  await nextTick();
  if (props.find && menu.value) {
    // On a phone its button may be near the edge.
    const out = menu.value.getBoundingClientRect().right + 8 - innerWidth;
    if (out > 0) menu.value.style.left = `${-out}px`;
  }
  (field.value ?? items().at(last ? -1 : 0))?.focus({ preventScroll: true });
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
  const row = props.find && at >= 0 ? COLUMNS : 1;
  const typing = e.target === field.value;
  if (typing && e.key === "Enter" && listed.value[0]) {
    e.preventDefault();
    return pick(listed.value[0].id);
  }
  const to = {
    ArrowDown: Math.min(at + row, row > 1 ? all.length - 1 : Infinity),
    ArrowUp: row > 1 ? at - row : at - 1 + all.length,
    ...(!typing && { Home: 0, End: all.length - 1 }),
    ...(row > 1 && { ArrowRight: at + 1, ArrowLeft: at - 1 + all.length }),
  }[e.key];
  if (row > 1 && to !== undefined && to < 0) {
    e.preventDefault();
    e.stopPropagation();
    return field.value?.focus();
  }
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
    <div v-if="open" ref="menu" class="menu" :class="{ end, up, grid: find }">
      <input
        v-if="find"
        ref="field"
        v-model="sought"
        type="search"
        maxlength="40"
        :aria-label="find"
        :placeholder="find"
      />
      <div role="menu" :aria-label="now || find ? label : undefined">
        <button
          v-for="c in listed"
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
          :title="find && c.label"
          :class="{ danger: c.danger, on: c.on }"
          @click="pick(c.id)"
        >
          <Icon v-if="c.icon" :name="c.icon" />
          <span>
            <span class="said" dir="auto">{{ c.label }}</span>
            <span v-if="c.hint" class="muted small">{{ c.hint }}</span>
          </span>
        </button>
        <button
          v-if="none"
          type="button"
          role="menuitem"
          class="none"
          tabindex="-1"
          @click="pick('')"
        >
          {{ none }}
        </button>
      </div>
    </div>
  </div>
</template>
