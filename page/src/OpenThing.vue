<script setup lang="ts">
import type { AppCard, AppPageText } from "office-ext-sdk";
import { computed, onBeforeUnmount, ref, useTemplateRef, watch } from "vue";
import Icon from "./Icon.vue";
import ImageTool from "./ImageTool.vue";
import ThingLook from "./ThingLook.vue";
import type { Words } from "./i18n";
import type { Box, Look, Thing } from "./model";
import PassageBar from "./PassageBar.vue";
import NoteSlide from "./NoteSlide.vue";
import TextView from "./TextView.vue";
import { shownAs } from "./layouts";
import { groundStyle, slideStyle, type Theme } from "./themes";
import { dayOf, kindOf, type Page } from "./useFacts";
import type { UrlOf } from "./useImages";

/** An arrow of the open thing, and what is at its other end. */
export interface Way {
  arrow: string;
  to: string;
  label: string;
  name: string;
  locked: boolean;
}

/** A thing open in the middle of the map. It is laid out at its full size and
 * drawn at the size it has now, so that its text never moves on the way. */
const props = defineProps<{
  thing: Thing;
  theme: Theme;
  page?: Page | null;
  /** Undefined while it is read, null when it could not be. */
  text?: AppPageText | null;
  card?: AppCard | null;
  column: string;
  /** Of an image, as NoteImage has it. */
  urlOf: UrlOf;
  name: string;
  box: Box;
  width: number;
  /** Once it is open. */
  height: number;
  /** From 0, closed, to 1. */
  p: number;
  before: Way[];
  after: Way[];
  /** Before an audience: without its buttons. */
  presenting?: boolean;
  canEdit: boolean;
  w: Words;
  locale: string;
}>();
const emit = defineEmits<{
  close: [];
  office: [];
  write: [];
  look: [fields: Look];
  /** To choose its layout. */
  layout: [];
  tick: [n: number, done: boolean];
  go: [way: Way];
  page: [id: string];
  link: [url: string];
  press: [];
  files: [files: File[], how: "add" | ""];
  images: [];
  arrange: [];
  describe: [];
  noImage: [id: string];
  point: [line: number, at: [number, number]];
  /** A note that one has to scroll. */
  long: [is: boolean];
  /** Words chosen in the page, for a note or a new page. */
  pull: [what: "note" | "page", words: string];
}>();

const style = computed(() => {
  const k = props.box.w / props.width;
  return {
    transform: `translate(${props.box.x}px, ${props.box.y}px) scale(${k})`,
    width: `${props.width}px`,
    height: `${props.box.h / k}px`,
    opacity: Math.min(1, props.p * 3),
  };
});
const look = computed(() =>
  props.thing.type === "note"
    ? slideStyle(props.theme, props.thing.color, shownAs(props.thing).layout)
    : groundStyle(props.theme),
);
const press = (e: MouseEvent) =>
  (e.target as Element).closest("button, a, input") || emit("press");
const body = useTemplateRef<HTMLElement>("body");
const head = useTemplateRef<HTMLElement>("head");
const nav = useTemplateRef<HTMLElement>("nav");
/** What the buttons over a note and the names under it leave to its words. */
const taken = ref(0);
const measure = () =>
  (taken.value =
    (head.value?.offsetHeight ?? 0) + (nav.value?.offsetHeight ?? 0));
const watcher = new ResizeObserver(measure);
watch(
  [head, nav],
  (now) => {
    watcher.disconnect();
    for (const el of now) if (el) watcher.observe(el);
    measure();
  },
  { flush: "post" },
);
onBeforeUnmount(() => watcher.disconnect());
const pulls = computed(
  () =>
    props.thing.type === "page" &&
    props.canEdit &&
    !!props.text &&
    !!body.value,
);
defineExpose({
  id: () => props.thing.id,
  focus: () => body.value?.focus({ preventScroll: true }),
  /** Whether there is more to read that way. */
  reads(down: boolean) {
    const b = body.value;
    if (!b) return false;
    return down
      ? b.scrollTop + b.clientHeight < b.scrollHeight - 2
      : b.scrollTop > 2;
  },
  scroll: (down: boolean) =>
    body.value?.scrollBy({
      top: (down ? 0.85 : -0.85) * body.value.clientHeight,
    }),
});
</script>

<template>
  <!-- Focusable, for Safari: a click on one of its buttons would else leave
       the keys to nobody. -->
  <section
    class="sheet"
    tabindex="-1"
    :class="[
      thing.type,
      thing.type === 'note' && `c-${thing.color}`,
      { small: width < 480, shown: presenting, moving: p < 1 },
    ]"
    :style="[look, style]"
    :aria-label="`${kindOf(thing, w)}: ${name}`"
    @click="press"
  >
    <header v-if="thing.type !== 'note' || !presenting" ref="head">
      <p v-if="thing.type !== 'note'" class="from">
        <Icon :name="thing.type" /><span dir="auto">{{
          thing.type === "page" ? page?.notebook : w.board
        }}</span>
      </p>
      <template v-if="!presenting">
        <button
          v-if="thing.type === 'page' || thing.type === 'card'"
          type="button"
          class="text"
          @click="emit('office')"
        >
          {{ w.openOffice }}
        </button>
        <template v-else-if="thing.type === 'note' && canEdit">
          <button
            type="button"
            class="text lay"
            aria-haspopup="dialog"
            @click="emit('layout')"
          >
            <Icon name="layout" />{{ w.layout }}
          </button>
          <ImageTool
            :note="thing"
            :w="w"
            @files="(files, how) => emit('files', files, how)"
            @images="emit('images')"
            @arrange="emit('arrange')"
            @describe="emit('describe')"
            @take-off="thing.image && emit('noImage', thing.image)"
          />
          <ThingLook
            :thing="thing"
            :w="w"
            @look="(fields) => emit('look', fields)"
          />
        </template>
        <!-- Who may write a page is known to Office alone. -->
        <button
          v-if="thing.type === 'page' || (thing.type !== 'card' && canEdit)"
          type="button"
          class="text"
          aria-keyshortcuts="E"
          @click="emit('write')"
        >
          {{ w.write }}
        </button>
        <button
          type="button"
          class="square"
          :aria-label="w.shrink"
          :title="w.shrink"
          @click="emit('close')"
        >
          <Icon name="close" />
        </button>
      </template>
    </header>
    <div
      ref="body"
      class="body"
      tabindex="0"
      role="group"
      :aria-label="name"
      :aria-describedby="pulls ? 'passage-help' : undefined"
    >
      <template v-if="thing.type === 'page'">
        <h2 dir="auto">{{ page?.title || w.untitled }}</h2>
        <template v-if="text">
          <TextView
            page
            :markdown="text.markdown"
            :w="w"
            @page="(id) => emit('page', id)"
            @link="(url) => emit('link', url)"
          />
          <p v-if="text.truncated" class="muted">{{ w.textCut }}</p>
        </template>
        <template v-else>
          <p class="lead" dir="auto">{{ page?.excerpt }}</p>
          <p v-if="text === null" class="muted">{{ w.textFailed }}</p>
        </template>
      </template>
      <template v-else-if="thing.type === 'card'">
        <h2 dir="auto">{{ card?.title || w.untitled }}</h2>
        <p v-if="card" class="facts">
          <span v-if="column" class="chip" dir="auto">{{ column }}</span>
          <span v-if="card.dueOn">{{ dayOf(card, locale) }}</span>
          <span v-if="card.ownerName" dir="auto">{{ card.ownerName }}</span>
          <span v-for="tag in card.tags" :key="tag" class="chip" dir="auto">{{
            tag
          }}</span>
        </p>
      </template>
      <NoteSlide
        v-else-if="thing.type === 'note'"
        :note="thing"
        :theme="theme"
        :url-of="urlOf"
        :width="width"
        :height="height - taken"
        :can-edit="canEdit"
        :move="canEdit && !presenting"
        :w="w"
        @point="(line, at) => emit('point', line, at)"
        @tick="(n, done) => emit('tick', n, done)"
        @page="(id) => emit('page', id)"
        @link="(url) => emit('link', url)"
        @no-image="(id) => emit('noImage', id)"
        @long="(is) => emit('long', is)"
      />
    </div>
    <template v-if="pulls">
      <p id="passage-help" class="sr">{{ w.passageHelp }}</p>
      <PassageBar
        :body="body!"
        :w="w"
        @pull="(what, words) => emit('pull', what, words)"
      />
    </template>
    <nav
      v-if="before.length || after.length"
      ref="nav"
      :style="{ maxHeight: `${height * 0.4}px` }"
      :aria-label="w.ways"
    >
      <ul v-for="side in [before, after]" :key="side === before ? 'b' : 'a'">
        <li v-for="way in side" :key="way.arrow">
          <button
            type="button"
            :disabled="way.locked"
            :title="way.name"
            @click="emit('go', way)"
          >
            <span v-if="side === before" aria-hidden="true">←</span>
            <span class="sr">{{ side === before ? w.wayFrom : w.wayTo }}</span>
            <span v-if="way.label" class="said-by" dir="auto">{{
              way.label
            }}</span>
            <span class="named" dir="auto">{{ way.name }}</span>
            <span v-if="side === after" aria-hidden="true">→</span>
          </button>
        </li>
      </ul>
    </nav>
  </section>
</template>
