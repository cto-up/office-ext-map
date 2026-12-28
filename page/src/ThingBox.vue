<script setup lang="ts">
import type { AppCard } from "office-ext-sdk";
import { computed } from "vue";
import Icon from "./Icon.vue";
import type { Words } from "./i18n";
import type { Thing } from "./model";
import { dayOf, type Page } from "./useFacts";

/** One thing of a map. What it says of a page or a card is given by Office. */
const props = defineProps<{
  thing: Thing;
  /** Null: the team cannot open it. Undefined: not read yet. */
  page?: Page | null;
  card?: AppCard | null;
  column?: string;
  name: string;
  selected: boolean;
  target: boolean;
  editing: boolean;
  canEdit: boolean;
  /** Open, it is only the ground of what is read over it. */
  open: boolean;
  /** Read, or passed by, on the way of a story. */
  told: boolean;
  /** Beside the open thing, and not joined to it. */
  dim: boolean;
  x: number;
  y: number;
  width: number;
  height: number;
  w: Words;
  locale: string;
}>();
defineEmits<{ takeOff: [] }>();

const locked = computed(
  () =>
    (props.thing.type === "page" && props.page === null) ||
    (props.thing.type === "card" && props.card === null),
);
const style = computed(() => ({
  transform: `translate(${props.x}px, ${props.y}px)`,
  width: `${props.width}px`,
  height: `${props.height}px`,
}));
const day = computed(() => (props.card ? dayOf(props.card, props.locale) : ""));
const initials = computed(() =>
  (props.card?.ownerName ?? "")
    .split(/\s+/)
    .slice(0, 2)
    .map((p) => [...p][0]?.toUpperCase() ?? "")
    .join(""),
);
const kind = computed(() => props.w.kinds[props.thing.type]);
</script>

<template>
  <div
    class="thing"
    :class="[
      thing.type,
      thing.type === 'note' && `c-${thing.color}`,
      { selected, target, locked, editing, open, told, dim },
    ]"
    :style="style"
    :data-id="thing.id"
    :inert="open"
    role="group"
    tabindex="0"
    :aria-label="`${kind}: ${name}`"
    :aria-current="selected || undefined"
  >
    <template v-if="locked">
      <p class="lock"><Icon name="lock" />{{ name }}</p>
      <button
        v-if="canEdit"
        type="button"
        class="text"
        @click.stop="$emit('takeOff')"
      >
        {{ w.takeOff }}
      </button>
    </template>
    <template v-else-if="thing.type === 'page'">
      <p class="from">
        <Icon name="page" /><span dir="auto">{{ page?.notebook }}</span>
      </p>
      <p class="title" dir="auto">{{ page?.title ?? w.waiting }}</p>
      <p class="excerpt" dir="auto">{{ page?.excerpt }}</p>
    </template>
    <template v-else-if="thing.type === 'card'">
      <p class="from">
        <Icon name="card" /><span>{{ w.board }}</span>
      </p>
      <p class="title" dir="auto">{{ card?.title ?? w.waiting }}</p>
      <p v-if="card" class="state">
        <span class="chip" dir="auto">{{ column }}</span>
        <span>{{ day }}</span>
        <span v-if="initials" class="face" :title="card.ownerName ?? ''">{{
          initials
        }}</span>
      </p>
    </template>
    <template v-else-if="thing.type === 'note'">
      <p v-if="!editing" class="words" dir="auto">
        <template v-if="thing.text">{{ thing.text }}</template>
        <span v-else class="muted">{{ w.noteEmpty }}</span>
      </p>
    </template>
    <p v-else class="head" data-head dir="auto">
      {{ editing || thing.type !== "group" ? "" : thing.title }}
    </p>
    <span
      v-if="selected && canEdit && !open"
      class="grip"
      data-grip
      :title="w.resize"
    />
  </div>
</template>
