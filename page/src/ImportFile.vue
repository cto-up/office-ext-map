<script setup lang="ts">
import type { AppPageRef, OfficeApp } from "office-ext-sdk";
import { computed, ref, shallowRef } from "vue";
import {
  CanvasError,
  MAX_FILE,
  placed,
  readCanvas,
  type Read,
} from "./canvasFile";
import DialogBox from "./DialogBox.vue";
import type { Words } from "./i18n";
import { cut, LIMIT } from "./model";
import type { Facts } from "./useFacts";
import type { Maps } from "./useMaps";

const props = defineProps<{
  app: OfficeApp;
  maps: Maps;
  facts: Facts;
  w: Words;
}>();
const emit = defineEmits<{ close: []; made: [id: string, name: string] }>();
const { busy } = props.maps;

const AT_ONCE = 200;
const reading = ref(false);
const wrong = ref("");
const got = shallowRef<{
  name: string;
  read: Read;
  things: ReturnType<typeof placed>;
} | null>(null);

const chunks = <T,>(all: T[]) =>
  Array.from({ length: Math.ceil(all.length / AT_ONCE) }, (_, i) =>
    all.slice(i * AT_ONCE, (i + 1) * AT_ONCE),
  );
/** Which pages and cards of Office the file names. */
async function look(read: Read) {
  const found = new Map<string, { type: "page" | "card"; ref: string }>();
  const files = [...read.files];
  for (const part of chunks(files)) {
    const pages = await props.app.findPagesByTitle(
      part.map(([, title]) => cut(title, 199)),
    );
    part.forEach(([key], i) => {
      const p = pages[i];
      if (p && !p.hidden) found.set(key, { type: "page", ref: p.id });
    });
  }
  const links = [...read.links];
  const asked: AppPageRef[] = [];
  for (const ids of chunks(
    links.flatMap(([, l]) => (l.type === "page" ? [l.ref] : [])),
  ))
    asked.push(...(await props.app.pages(ids)));
  const open = new Set(asked.flatMap((p) => (p.hidden ? [] : [p.id])));
  if (links.some(([, l]) => l.type === "card")) await props.facts.readBoard();
  for (const [key, l] of links)
    if (l.type === "page" ? open.has(l.ref) : props.facts.cardOf(l.ref))
      found.set(key, l);
  return found;
}

function why(e: unknown): string {
  const said = props.w.fileWrong;
  if (!(e instanceof CanvasError)) return (e as Error).message || said.notRead;
  const size = new Intl.NumberFormat(props.app.context.locale, {
    maximumFractionDigits: 2,
  }).format(Math.ceil((e.size / MAX_FILE) * 100) / 100);
  const mb = props.app.context.locale.startsWith("fr") ? "Mo" : "MB";
  if (e.why === "tooLarge") return said.tooLarge(`${size} ${mb}`);
  if (e.why === "notCanvas") return said.notCanvas;
  if (e.why === "textTooLong") return said.textTooLong(e.size, e.text);
  return said[e.why](e.size);
}
async function chosen(e: Event) {
  const input = e.target as HTMLInputElement;
  const file = input.files?.[0];
  input.value = "";
  if (!file) return;
  got.value = null;
  wrong.value = "";
  reading.value = true;
  try {
    // Its size alone says no: a huge file is not read.
    if (file.size > MAX_FILE) throw new CanvasError("tooLarge", file.size);
    const read = readCanvas(await file.text(), file.size);
    const name =
      file.name.replace(/\.(canvas|json)$/i, "").trim() || props.w.untitled;
    got.value = {
      name: [...name].slice(0, LIMIT.name).join("").trim(),
      read,
      things: placed(read, await look(read)),
    };
  } catch (e) {
    wrong.value = why(e);
  }
  reading.value = false;
}

const comes = computed(() => {
  if (!got.value) return [];
  const { read, things } = got.value;
  const of = (...types: string[]) =>
    things.filter((t) => types.includes(t.type)).length;
  const files = things.filter(
    (t) => t.type === "note" && read.files.has(t.key),
  ).length;
  const { counts } = props.w;
  const { backgrounds, arrows, others } = read.leftOut;
  return [
    [of("page", "card"), counts.pages],
    [of("note") - files, counts.notes],
    [of("group"), counts.groups],
    [read.arrows.length, counts.arrows],
    [files, counts.files],
    [backgrounds, counts.backgrounds],
    [arrows + others, counts.lost],
  ].flatMap(([n, say]) =>
    n ? [(say as (n: number) => string)(n as number)] : [],
  );
});
async function make() {
  const { name, things, read } = got.value!;
  const { id, why } = await props.maps.bring(name, things, read.arrows);
  if (id) emit("made", id, name);
  else wrong.value = why!;
}
</script>

<template>
  <DialogBox
    :heading="w.importTitle"
    :close="w.close"
    @close="!busy && emit('close')"
  >
    <p class="muted">{{ w.importHint }}</p>
    <label class="quiet file" :class="{ off: busy }">
      {{ w.chooseFile }}
      <input
        type="file"
        class="sr"
        accept=".canvas,.json,application/json"
        :disabled="busy"
        @change="chosen"
      />
    </label>
    <p v-if="wrong" class="wrong" role="alert">{{ wrong }}</p>
    <p v-if="reading || busy" class="muted" role="status">
      {{ busy ? w.making : w.reading }}
    </p>
    <div v-if="got" role="status">
      <h3 dir="auto">{{ got.name }}</h3>
      <p class="muted small">{{ w.comes }}</p>
      <ul class="comes">
        <li v-for="line in comes" :key="line">{{ line }}</li>
      </ul>
    </div>
    <footer>
      <button
        type="button"
        class="quiet"
        :disabled="busy"
        @click="emit('close')"
      >
        {{ w.cancel }}
      </button>
      <button type="button" class="main" :disabled="!got || busy" @click="make">
        {{ w.importMake }}
      </button>
    </footer>
  </DialogBox>
</template>
