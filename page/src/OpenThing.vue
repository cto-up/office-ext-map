<script setup lang="ts">
import type { AppCard, AppPageText } from "office-ext-sdk";
import { computed, useTemplateRef } from "vue";
import Icon from "./Icon.vue";
import ImageTool from "./ImageTool.vue";
import NoteImage from "./NoteImage.vue";
import ThingLook from "./ThingLook.vue";
import type { Words } from "./i18n";
import type { Box, Look, Thing } from "./model";
import PassageBar from "./PassageBar.vue";
import TextView from "./TextView.vue";
import { dayOf, kindOf, type Page } from "./useFacts";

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
  page?: Page | null;
  /** Undefined while it is read, null when it could not be. */
  text?: AppPageText | null;
  card?: AppCard | null;
  column: string;
  /** Of its image, as NoteImage has it. */
  url?: string | null;
  name: string;
  box: Box;
  width: number;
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
  tick: [n: number, done: boolean];
  go: [way: Way];
  page: [id: string];
  link: [url: string];
  press: [];
  files: [files: File[]];
  describe: [];
  noImage: [];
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
const press = (e: MouseEvent) =>
  (e.target as Element).closest("button, a, input") || emit("press");
const body = useTemplateRef<HTMLElement>("body");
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
      { small: width < 480 },
    ]"
    :style="style"
    :aria-label="`${kindOf(thing, w)}: ${name}`"
    @click="press"
  >
    <header>
      <p class="from">
        <Icon :name="thing.type" /><span dir="auto">{{
          thing.type === "page"
            ? page?.notebook
            : thing.type === "card"
              ? w.board
              : w.note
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
          <ImageTool
            :note="thing"
            :w="w"
            @files="(files) => emit('files', files)"
            @describe="emit('describe')"
            @take-off="emit('noImage')"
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
      <div v-else-if="thing.type === 'note'" class="words">
        <NoteImage
          v-if="thing.image"
          :note="thing"
          :url="url"
          :can-edit="canEdit"
          :w="w"
          @take-off="emit('noImage')"
        />
        <Icon v-if="thing.icon" class="mark" :name="thing.icon" />
        <TextView
          v-if="thing.text.trim()"
          :markdown="thing.text"
          :tick="canEdit"
          :w="w"
          @page="(id) => emit('page', id)"
          @link="(url) => emit('link', url)"
          @tick="(n, done) => emit('tick', n, done)"
        />
        <p v-else-if="!thing.image" class="muted">{{ w.noteEmpty }}</p>
      </div>
    </div>
    <template v-if="pulls">
      <p id="passage-help" class="sr">{{ w.passageHelp }}</p>
      <PassageBar
        :body="body!"
        :w="w"
        @pull="(what, words) => emit('pull', what, words)"
      />
    </template>
    <nav v-if="before.length || after.length" :aria-label="w.ways">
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
