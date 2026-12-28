<script setup lang="ts">
import type { OfficeApp } from "office-ext-sdk";
import {
  computed,
  onBeforeUnmount,
  onMounted,
  ref,
  shallowRef,
  useTemplateRef,
  watch,
} from "vue";
import DialogBox from "./DialogBox.vue";
import Icon from "./Icon.vue";
import type { Words } from "./i18n";
import { linkOf, looksLikeLink } from "./place";
import type { Facts, Page } from "./useFacts";

export interface Found {
  type: "page" | "card";
  ref: string;
  title: string;
  where: string;
}
const props = defineProps<{
  app: OfficeApp;
  facts: Facts;
  onMap: (type: string, ref: string) => boolean;
  w: Words;
}>();
const emit = defineEmits<{
  close: [];
  add: [picked: Found[]];
  create: [title: string];
}>();

const MAX_Q = 200;
const SHOWN = 20;
const q = ref("");
const kind = ref<"all" | "page" | "card">("all");
const pages = shallowRef<Page[]>([]);
const finding = ref(false);
const said = ref("");
const picked = shallowRef(new Map<string, Found>());
const field = useTemplateRef<HTMLInputElement>("field");
onMounted(() => field.value?.focus());

const failed = (e: unknown) =>
  (said.value = (e as Error).message || props.w.notRead);
void props.facts.readBoard().catch(failed);

const plain = (s: string) =>
  s.normalize("NFD").replace(/\p{M}/gu, "").toLowerCase();
const link = computed(() => linkOf(q.value));

let turn = 0;
let timer: ReturnType<typeof setTimeout> | undefined;
watch(q, () => {
  clearTimeout(timer);
  said.value = "";
  const mine = ++turn;
  const text = q.value.trim();
  if (!text || (looksLikeLink(text) && !link.value)) {
    pages.value = [];
    finding.value = false;
    if (text) said.value = props.w.otherLink;
    return;
  }
  finding.value = true;
  timer = setTimeout(async () => {
    try {
      const at = link.value;
      const list = at
        ? at.type === "page"
          ? await props.app.pages([at.ref])
          : []
        : await props.app.findPages(text);
      if (mine !== turn) return;
      props.facts.keep(list);
      pages.value = list.filter((p): p is Page => !p.hidden);
    } catch (e) {
      if (mine === turn) failed(e);
    }
    if (mine === turn) finding.value = false;
  }, 250);
});
onBeforeUnmount(() => {
  turn++;
  clearTimeout(timer);
});

const cards = computed(() => {
  const text = plain(q.value.trim());
  if (!text) return [];
  const all = [...props.facts.cards.value.values()];
  return link.value
    ? all.filter((c) => link.value!.type === "card" && c.id === link.value!.ref)
    : all.filter((c) => plain(c.title).includes(text));
});
const found = computed<Found[]>(() => [
  ...(kind.value === "card"
    ? []
    : pages.value.map((p) => ({
        type: "page" as const,
        ref: p.id,
        title: p.title || props.w.untitled,
        where: props.w.pageIn(p.notebook),
      }))),
  ...(kind.value === "page"
    ? []
    : cards.value.slice(0, SHOWN).map((c) => ({
        type: "card" as const,
        ref: c.id,
        title: c.title,
        where: [props.w.kinds.card, props.facts.columnOf(c)]
          .filter(Boolean)
          .join(", "),
      }))),
]);
const none = computed(
  () =>
    !!q.value.trim() && !finding.value && !said.value && !found.value.length,
);
function tick(f: Found) {
  const next = new Map(picked.value);
  if (!next.delete(f.ref)) next.set(f.ref, f);
  picked.value = next;
}
const add = () => picked.value.size && emit("add", [...picked.value.values()]);
</script>

<template>
  <DialogBox
    :heading="w.existing"
    :close="w.close"
    class="add"
    @close="emit('close')"
  >
    <label class="find">
      <Icon name="find" />
      <input
        ref="field"
        v-model="q"
        type="text"
        :maxlength="MAX_Q"
        :aria-label="w.find"
        :placeholder="w.find"
        dir="auto"
      />
    </label>
    <div class="seg" role="group" :aria-label="w.kindsShown">
      <button
        v-for="k in ['all', 'page', 'card'] as const"
        :key="k"
        type="button"
        :aria-pressed="kind === k"
        @click="kind = k"
      >
        {{ k === "all" ? w.all : k === "page" ? w.pages : w.cards }}
      </button>
    </div>
    <p v-if="said" class="wrong" role="alert">{{ said }}</p>
    <div v-else-if="none" class="none" role="status">
      <p>
        {{
          !link
            ? w.noneFound
            : link.type === "page"
              ? w.cannotOpen
              : w.cannotOpenCard
        }}
      </p>
      <button
        v-if="!link"
        type="button"
        class="quiet"
        @click="emit('create', q.trim())"
      >
        <Icon name="page" />{{ w.newPage }}
      </button>
    </div>
    <p v-else class="muted small" role="status">
      {{ !q.trim() ? w.findHint : finding ? w.finding : w.found(found.length) }}
    </p>
    <ul v-if="found.length" class="found">
      <li v-for="f in found" :key="f.ref">
        <label :class="{ off: onMap(f.type, f.ref) }">
          <input
            v-if="!onMap(f.type, f.ref)"
            type="checkbox"
            :checked="picked.has(f.ref)"
            @change="tick(f)"
          />
          <Icon :name="f.type" />
          <span class="grow">
            <span class="said" dir="auto">{{ f.title }}</span>
            <span class="muted small" dir="auto">{{ f.where }}</span>
          </span>
          <span v-if="onMap(f.type, f.ref)" class="muted small">{{
            w.onTheMap
          }}</span>
        </label>
      </li>
    </ul>
    <footer>
      <p class="muted small grow">{{ w.onlyShared }}</p>
      <button type="button" class="main" :disabled="!picked.size" @click="add">
        {{ w.addN(picked.size) }}
      </button>
    </footer>
  </DialogBox>
</template>
