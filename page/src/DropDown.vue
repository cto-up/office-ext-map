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
  /** Those of one theme are together, under its name. */
  theme?: string;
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
const above = ref(false);
const plain = (s: string) =>
  s.normalize("NFD").replace(/\p{M}/gu, "").toLowerCase();
const listed = computed(() => {
  const word = plain(sought.value.trim());
  if (!word) return props.choices;
  // The name itself, then what starts with the word, has it, is of the theme.
  const rank = ({ label, theme = "" }: Choice) => {
    const name = plain(label);
    if (name === word) return 0;
    if (name.startsWith(word)) return 1;
    if (name.includes(word)) return 2;
    return plain(theme).includes(word) ? 3 : 4;
  };
  return props.choices
    .map((c) => ({ c, at: rank(c) }))
    .filter(({ at }) => at < 4)
    .sort((a, b) => a.at - b.at)
    .map(({ c }) => c);
});
/** By theme, until something is sought. */
const parts = computed(() => {
  if (sought.value.trim()) return [{ theme: "", choices: listed.value }];
  const all = new Map<string, Choice[]>();
  for (const c of listed.value) {
    const theme = c.theme ?? "";
    all.set(theme, [...(all.get(theme) ?? []), c]);
  }
  return [...all].map(([theme, choices]) => ({ theme, choices }));
});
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
  above.value = false;
  sought.value = "";
  document.addEventListener("pointerdown", outside, true);
  await nextTick();
  if (menu.value) {
    // Its button may be near the edge.
    const at = menu.value.getBoundingClientRect();
    const out = at.right + 8 - innerWidth;
    if (out > 0 && !props.end) menu.value.style.left = `${-out}px`;
    const view = root.value?.closest(".canvas")?.getBoundingClientRect();
    const over =
      (button.value?.getBoundingClientRect().top ?? 0) - (view?.top ?? 0);
    const under = (view?.bottom ?? innerHeight) - at.top;
    above.value = at.height > under && over > under;
    if (props.find) {
      const room = above.value ? over : under;
      menu.value.style.maxHeight = `${room - 14}px`;
    }
    await nextTick();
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

/** Of pictures in rows, the nearest one in the row above or below; -1 for none. */
function across(all: HTMLElement[], at: number, down: boolean) {
  const boxes = all.map((el) => el.getBoundingClientRect());
  const from = boxes[at]!;
  const far = (b: DOMRect) =>
    Math.abs(b.top - from.top) * 100 + Math.abs(b.left - from.left);
  let best = -1;
  boxes.forEach((b, i) => {
    const there = down ? b.top >= from.bottom : b.bottom <= from.top;
    if (there && (best < 0 || far(b) < far(boxes[best]!))) best = i;
  });
  return best;
}

function key(e: KeyboardEvent) {
  if (!open.value) return;
  const all = items();
  const at = all.indexOf(document.activeElement as HTMLElement);
  const grid = !!props.find && at >= 0;
  const typing = e.target === field.value;
  if (typing && e.key === "Enter" && listed.value[0]) {
    e.preventDefault();
    return pick(listed.value[0].id);
  }
  const to = {
    ArrowDown: grid ? Math.max(at, across(all, at, true)) : at + 1,
    ArrowUp: grid ? across(all, at, false) : at - 1 + all.length,
    ...(!typing && { Home: 0, End: all.length - 1 }),
    ...(grid && { ArrowRight: at + 1, ArrowLeft: at - 1 + all.length }),
  }[e.key];
  if (grid && to !== undefined && to < 0) {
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
    <div
      v-if="open"
      ref="menu"
      class="menu"
      :class="{ end, up: up || above, grid: find }"
    >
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
        <div
          v-for="part in parts"
          :key="part.theme"
          class="part"
          :role="part.theme ? 'group' : 'none'"
          :aria-label="part.theme || undefined"
        >
          <p v-if="part.theme" class="muted small" aria-hidden="true">
            {{ part.theme }}
          </p>
          <button
            v-for="c in part.choices"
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
        </div>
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
