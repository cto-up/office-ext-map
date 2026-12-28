<script setup lang="ts">
import { textHtml, type TextThing } from "office-ext-sdk/text";
import "office-ext-sdk/text.css";
import { computed, nextTick, useTemplateRef } from "vue";
import type { Words } from "./i18n";
import { linkOf, SHOWN_IN_OFFICE } from "./pageText";

/** A text in Markdown: a page's, or a note's. */
const props = defineProps<{
  markdown: string;
  /** Of a page: Office fills some of its blocks, and holds its pictures. */
  page?: boolean;
  /** Its boxes can be ticked. */
  tick?: boolean;
  w: Words;
}>();
const emit = defineEmits<{
  page: [id: string];
  link: [url: string];
  tick: [n: number, done: boolean];
}>();

const inOffice = ({ kind, info, text }: TextThing) =>
  kind === "image" || SHOWN_IN_OFFICE.has(info)
    ? {
        words: `${(kind === "image" && text) || (kind === "image" ? props.w.picture : props.w.live)} · ${props.w.inOffice}`,
      }
    : undefined;
const html = computed(() =>
  textHtml(props.markdown, {
    // Under the title of its page, or of the map.
    largest: props.page ? 3 : 2,
    boxes: props.tick ? "tick" : "read",
    link: (href) => !!linkOf(href),
    place: props.page ? inOffice : undefined,
  }),
);

const root = useTemplateRef<HTMLElement>("root");
function click(e: MouseEvent) {
  const el = e.target as HTMLElement;
  const a = el.closest("a");
  if (a) {
    e.preventDefault();
    e.stopPropagation();
    const to = linkOf(a.getAttribute("href") ?? "");
    if (to && "page" in to) emit("page", to.page);
    else if (to) emit("link", to.url);
  }
  const n = (el as HTMLInputElement).dataset.box;
  if (n === undefined) return;
  e.stopPropagation();
  const done = (el as HTMLInputElement).checked;
  // The text says whether it is ticked, once it is changed.
  e.preventDefault();
  emit("tick", Number(n), done);
  void nextTick(() =>
    root.value
      ?.querySelector<HTMLElement>(`[data-box="${n}"]`)
      ?.focus({ preventScroll: true }),
  );
}
</script>

<template>
  <div
    ref="root"
    class="office-text"
    dir="auto"
    @click="click"
    @dragstart="
      (e) =>
        (e.target as Element).nodeName === 'A' && !page && e.preventDefault()
    "
    v-html="html"
  />
</template>
