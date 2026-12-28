<script setup lang="ts">
import type { AppPageLinks, OfficeApp } from "office-ext-sdk";
import { computed, onBeforeUnmount, ref, shallowRef, watch } from "vue";
import Icon from "./Icon.vue";
import type { Words } from "./i18n";
import type { Facts, Page } from "./useFacts";

const props = defineProps<{
  app: OfficeApp;
  facts: Facts;
  /** The page in the middle; empty until one is chosen. */
  at: string;
  /** The pages of the map. */
  mine: Set<string>;
  mapName: string;
  canEdit: boolean;
  w: Words;
}>();
const emit = defineEmits<{
  go: [page: string];
  open: [page: string];
  /** way: whether the page links to the one in the middle, or is linked. */
  add: [page: Page, way: "from" | "to" | null];
}>();

const SIDE = 100;
const links = shallowRef<AppPageLinks | null>(null);
const failed = ref("");
let turn = 0;
async function read() {
  const mine = ++turn;
  links.value = null;
  failed.value = "";
  if (!props.at) return;
  try {
    const [page, all] = await Promise.all([
      props.app.pages([props.at]),
      props.app.pageLinks(props.at),
    ]);
    if (mine !== turn) return;
    props.facts.keep([...page, ...all.from, ...all.to]);
    links.value = all;
  } catch (e) {
    if (mine !== turn) return;
    if ((e as { code?: string }).code === "not_found")
      props.facts.keep([{ id: props.at, hidden: true }]);
    else failed.value = (e as Error).message || props.w.notRead;
  }
}
watch(() => props.at, read, { immediate: true });
onBeforeUnmount(() => turn++);
defineExpose({ read });

const middle = computed(() => props.facts.pageOf(props.at));
const sides = computed(() =>
  (["from", "to"] as const).map((way) => ({
    way,
    name: way === "from" ? props.w.linkTo : props.w.linksFrom,
    none: way === "from" ? props.w.noneTo : props.w.noneFrom,
    more: !!links.value?.truncated && links.value[way].length >= SIDE,
    pages: (links.value?.[way] ?? [])
      .filter((p): p is Page => !p.hidden)
      .slice(0, SIDE)
      .sort(
        (a, b) =>
          Number(props.mine.has(b.id)) - Number(props.mine.has(a.id)) ||
          a.title.localeCompare(b.title, props.app.context.locale),
      ),
  })),
);
const starts = computed(() =>
  [...props.mine]
    .flatMap((id) => props.facts.pageOf(id) ?? [])
    .sort((a, b) => a.title.localeCompare(b.title, props.app.context.locale)),
);

const q = ref("");
const found = shallowRef<Page[] | null>(null);
let timer: ReturnType<typeof setTimeout> | undefined;
watch(q, () => {
  clearTimeout(timer);
  const text = q.value.trim();
  if (!text) return void (found.value = null);
  timer = setTimeout(async () => {
    try {
      const list = await props.app.findPages(text);
      if (q.value.trim() === text)
        found.value = list.filter((p): p is Page => !p.hidden);
    } catch (e) {
      failed.value = (e as Error).message || props.w.notRead;
    }
  }, 250);
});
onBeforeUnmount(() => clearTimeout(timer));
</script>

<template>
  <div class="around">
    <p v-if="failed" class="wrong" role="alert">
      {{ failed }}
      <button type="button" class="text" @click="read">{{ w.retry }}</button>
    </p>
    <template v-if="!at">
      <div class="choose">
        <label class="find">
          <Icon name="find" />
          <input
            v-model="q"
            type="text"
            maxlength="200"
            :aria-label="w.choose"
            :placeholder="w.choose"
            dir="auto"
          />
        </label>
        <p v-if="found && !found.length" role="status">{{ w.noneFound }}</p>
        <template v-else>
          <h2 v-if="!found && starts.length">{{ w.fromMap }}</h2>
          <ul>
            <li v-for="p in found ?? starts" :key="p.id">
              <button type="button" class="row" @click="emit('go', p.id)">
                <Icon name="page" />
                <span class="grow">
                  <span class="said" dir="auto">{{
                    p.title || w.untitled
                  }}</span>
                  <span class="muted small" dir="auto">{{ p.notebook }}</span>
                </span>
              </button>
            </li>
          </ul>
        </template>
      </div>
    </template>
    <p v-else-if="middle === null" role="status" class="note">
      {{ w.cannotOpen }}
    </p>
    <p v-else-if="!links && !failed" role="status" class="note muted">
      {{ w.finding }}
    </p>
    <div v-else-if="links && middle" class="sides">
      <article class="middle">
        <p class="muted small" dir="auto">
          {{ middle.notebook
          }}<template v-if="mine.has(at)">. {{ w.onTheMap }}</template>
        </p>
        <h2 dir="auto">{{ middle.title || w.untitled }}</h2>
        <p class="excerpt" dir="auto">{{ middle.excerpt }}</p>
        <div class="acts">
          <button type="button" class="text" @click="emit('open', at)">
            {{ w.open }}
          </button>
          <button
            v-if="canEdit && !mine.has(at)"
            type="button"
            class="text"
            :aria-label="w.addThis(middle.title)"
            @click="emit('add', middle, null)"
          >
            {{ w.add }}
          </button>
        </div>
      </article>
      <section v-for="s in sides" :key="s.way" :class="s.way">
        <h2>{{ s.name }}</h2>
        <p v-if="!s.pages.length" class="muted small pad">
          {{ s.none }}
          <template v-if="s.way === 'from'">{{ w.howToLink }}</template>
        </p>
        <p v-if="s.more" class="muted small pad" role="status">
          {{ w.over100 }}
        </p>
        <ul>
          <li v-for="p in s.pages" :key="p.id" class="near">
            <button type="button" class="row" @click="emit('go', p.id)">
              <Icon name="page" />
              <span class="grow">
                <span class="said" dir="auto">{{ p.title || w.untitled }}</span>
                <span class="muted small" dir="auto">{{ p.notebook }}</span>
                <span class="excerpt muted small" dir="auto">{{
                  p.excerpt
                }}</span>
              </span>
            </button>
            <span v-if="mine.has(p.id)" class="muted small on">{{
              w.onTheMap
            }}</span>
            <button
              v-else-if="canEdit"
              type="button"
              class="square"
              :aria-label="w.addThis(p.title)"
              :title="w.addThis(p.title)"
              @click="emit('add', p, s.way)"
            >
              <Icon name="plus" />
            </button>
          </li>
        </ul>
      </section>
      <p class="muted small hint">{{ w.aroundHint(mapName) }}</p>
    </div>
  </div>
</template>
