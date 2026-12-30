<script setup lang="ts">
import type { AppCard, AppPerson } from "office-ext-sdk";
import { computed, ref, useTemplateRef, watch } from "vue";
import Icon from "./Icon.vue";
import MapPicture from "./MapPicture.vue";
import NoteImage from "./NoteImage.vue";
import type { Words } from "./i18n";
import { NOTE_EDGE, picturesOf, type Thing } from "./model";
import { HEAD_LINE, headSize } from "./headSize";
import { wholeLines } from "./lines";
import TextView from "./TextView.vue";
import { dayOf, kindOf, linesOf, type Page } from "./useFacts";

/** One thing of a map. What it says of a page or a card is given by Office. */
const props = defineProps<{
  thing: Thing;
  /** Null: the team cannot open it. Undefined: not read yet. */
  page?: Page | null;
  card?: AppCard | null;
  column?: string;
  /** What the map that is shown holds; null once it is deleted. */
  held?: { things: Thing[]; said: string } | null;
  /** Of its image, as NoteImage has it. */
  url?: string | null;
  name: string;
  selected: boolean;
  target: boolean;
  editing: boolean;
  /** Who else writes in it. */
  writers?: AppPerson[];
  canEdit: boolean;
  /** Open, it is only the ground of what is read over it. */
  open: boolean;
  /** Read, or passed by, on the way of a story. */
  told: boolean;
  /** Beside the open thing, and not joined to it. */
  dim: boolean;
  folded?: boolean;
  /** How many things are in a group. */
  count?: number;
  /** Going into a group that folds, or out of it. */
  scale: number;
  opacity: number;
  x: number;
  y: number;
  width: number;
  height: number;
  w: Words;
  locale: string;
}>();
defineEmits<{
  takeOff: [];
  page: [id: string];
  link: [url: string];
  tick: [n: number, done: boolean];
  noImage: [];
}>();

const locked = computed(
  () =>
    (props.thing.type === "page" && props.page === null) ||
    (props.thing.type === "card" && props.card === null) ||
    (props.thing.type === "submap" && !props.held),
);
const style = computed(() => ({
  transform:
    `translate(${props.x}px, ${props.y}px)` +
    (props.scale < 1 ? ` scale(${props.scale})` : ""),
  opacity: props.opacity < 1 ? props.opacity : undefined,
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
const kind = computed(() => kindOf(props.thing, props.w));

/** Its images, but the first. */
const more = computed(() =>
  props.thing.type === "note" ? picturesOf(props.thing).length - 1 : 0,
);

/** Under this height, there is room for the icon alone. */
const TITLED = 100;
/** A note with an icon says its first line only. */
const lines = computed(() =>
  props.thing.type === "note" && props.thing.icon && props.height >= TITLED
    ? linesOf(props.thing.text)
    : [],
);

/** What is beside the name of a folded group, with an icon or without, and
 * above and below it. */
const BESIDE = { icon: 98, none: 32, high: 38 };
/** As many dots as there is room for. */
const DOTS = 20;
const sized = (...of: Parameters<typeof headSize>) => {
  const { size, lines } = headSize(...of);
  return {
    fontSize: `${size}px`,
    lineHeight: HEAD_LINE,
    webkitLineClamp: lines,
  };
};
const head = computed(() => {
  const t = props.thing;
  if (!props.folded || t.type !== "group") return undefined;
  return sized(
    props.name,
    props.width - (t.icon ? BESIDE.icon : BESIDE.none),
    props.height - BESIDE.high,
    true,
  );
});
/** The first line of a note takes up to half of it; its icon has the rest. */
const first = computed(() =>
  sized(
    lines.value.length > 1 ? `${props.name} …` : props.name,
    props.width - NOTE_EDGE,
    (props.height - NOTE_EDGE) / 2,
  ),
);

/** Of a note with more than it has room for: the height of what is shown. */
const cut = ref(0);
const text = useTemplateRef<InstanceType<typeof TextView>>("text");
const MORE = 18;
/** What the words may take of a note, under its image. */
const UNDER = 0.5;
watch(
  () => [
    text.value,
    props.width,
    props.height,
    props.thing.type === "note" && props.thing.text,
    props.thing.type === "note" && props.thing.image,
  ],
  () => {
    const el = text.value?.$el as HTMLElement | undefined;
    if (!el || props.thing.type !== "note") return;
    const room = (props.height - NOTE_EDGE) * (props.thing.image ? UNDER : 1);
    cut.value =
      el.offsetHeight > room ? wholeLines(el, Math.max(MORE, room - MORE)) : 0;
  },
  { flush: "post", immediate: true },
);
</script>

<template>
  <div
    class="thing"
    :class="[
      thing.type,
      thing.type === 'note' && thing.image && 'pictured',
      'color' in thing && thing.color && `c-${thing.color}`,
      { selected, target, locked, editing, open, told, dim, folded },
    ]"
    :style="style"
    :data-id="thing.id"
    :data-head="folded || undefined"
    :inert="open"
    role="group"
    tabindex="0"
    :aria-label="
      `${kind}: ${name}` + (folded ? `, ${w.foldedSaid(count ?? 0)}` : '')
    "
    :title="folded ? w.inside(count ?? 0) : undefined"
    :aria-current="selected || undefined"
  >
    <p
      v-if="writers?.length && !editing"
      class="writes"
      :style="{ borderColor: writers[0]!.color }"
    >
      {{ w.writes(writers[0]!.name, writers.length - 1) }}
    </p>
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
    <template v-else-if="thing.type === 'submap'">
      <div class="sight">
        <MapPicture v-if="held?.things.length" :things="held.things" />
      </div>
      <p class="title" dir="auto">{{ name }}</p>
      <p class="from">
        <Icon name="submap" /><span>{{ held?.said }}</span>
      </p>
    </template>
    <template v-else-if="thing.type === 'note'">
      <template v-if="!editing">
        <NoteImage
          v-if="thing.image"
          :alt="thing.imageAlt"
          :url="url"
          :can-edit="canEdit"
          :w="w"
          @take-off="$emit('noImage')"
        />
        <span v-if="more > 0" class="more-of small" :title="w.moreImages(more)"
          ><span aria-hidden="true">+{{ more }}</span
          ><span class="sr">{{ w.moreImages(more) }}</span></span
        >
        <template v-if="thing.icon">
          <Icon class="mark" :name="thing.icon" />
          <p v-if="lines.length" class="first" :style="first" dir="auto">
            {{ name }}
            <span v-if="lines.length > 1 && !name.endsWith('…')">…</span>
          </p>
        </template>
        <div
          v-else-if="thing.text.trim()"
          class="words"
          :style="cut ? { height: `${cut}px` } : undefined"
        >
          <TextView
            ref="text"
            :markdown="thing.text"
            :tick="canEdit"
            :w="w"
            @page="(id) => $emit('page', id)"
            @link="(url) => $emit('link', url)"
            @tick="(n, done) => $emit('tick', n, done)"
          />
        </div>
        <p v-else-if="!thing.image" class="muted">{{ w.noteEmpty }}</p>
        <p v-if="cut && !thing.icon" class="cut" aria-hidden="true">…</p>
      </template>
    </template>
    <template v-else>
      <Icon
        v-if="thing.type === 'group' && thing.icon"
        class="mark"
        data-head
        :name="thing.icon"
      />
      <p class="head" :style="head" data-head dir="auto">
        {{
          editing ? "" : folded || thing.type !== "group" ? name : thing.title
        }}
      </p>
      <p v-if="folded && !count" class="inside">{{ w.inside(0) }}</p>
      <svg v-else-if="folded" class="holds" aria-hidden="true">
        <path :d="`M3 3h${(Math.min(count!, DOTS) - 1) * 11 + 1}`" />
      </svg>
    </template>
    <span
      v-if="selected && canEdit && !open && !folded"
      class="grip"
      data-grip
      :title="w.resize"
    />
  </div>
</template>
