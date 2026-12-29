<script setup lang="ts">
import {
  computed,
  nextTick,
  onBeforeUnmount,
  onMounted,
  reactive,
  ref,
  useTemplateRef,
  watch,
} from "vue";
import DialogBox from "./DialogBox.vue";
import type { Words } from "./i18n";
import { chars, LIMIT, type NoteEl } from "./model";
import SmallSlide from "./SmallSlide.vue";
import {
  BACKGROUNDS,
  FONT_KEYS,
  FONTS,
  NOTES,
  sameTheme,
  WORD_SIZES,
  type Theme,
} from "./themes";
import type { UrlOf } from "./useImages";

/** One theme of the team, beside notes that change with it. Nothing is kept
 * until it is saved. */
const props = defineProps<{
  /** As it was when it was opened, or what a new one starts from. */
  from: Theme;
  fresh: boolean;
  /** As the team has it now; none once it is deleted. */
  now?: Theme;
  /** Who changed it since. */
  by: string;
  usedBy: number;
  notes: NoteEl[];
  /** Of an image, as NoteImage has it. */
  urlOf: UrlOf;
  refused: string;
  busy: boolean;
  w: Words;
}>();
const emit = defineEmits<{
  close: [];
  save: [theme: Theme, fresh: boolean];
  unsaved: [on: boolean];
}>();
const mine = reactive<Theme>({ ...props.from });
/** Another one after each change: a slide is measured again for a new theme. */
const drawn = computed(() => ({ ...mine }));
const name = useTemplateRef<HTMLInputElement>("name");
onMounted(() => {
  name.value?.focus();
  if (props.fresh) name.value?.select();
});
const dirty = computed(() => !sameTheme(mine, props.from));
watch(dirty, (on) => emit("unsaved", on));
onBeforeUnmount(() => emit("unsaved", false));

const length = computed(() => chars(mine.name.trim()));
const wrong = computed(() =>
  length.value > LIMIT.name ? props.w.tooMany.name(length.value) : "",
);
/** What must be answered first: it takes the place of the buttons. */
const asked = ref<"" | "close" | "moved">("");
const main = useTemplateRef<HTMLButtonElement>("main");
async function ask(what: typeof asked.value) {
  asked.value = what;
  await nextTick();
  if (what) main.value?.focus();
  else name.value?.focus();
}
function close() {
  if (asked.value) return void ask("");
  if (dirty.value) return void ask("close");
  emit("close");
}
function save() {
  if (props.busy) return;
  if (!length.value || wrong.value) return void ask("");
  if (!props.fresh && !(props.now && sameTheme(props.now, props.from)))
    return void ask("moved");
  send(props.fresh);
}
const send = (fresh: boolean) =>
  emit("save", { ...mine, name: mine.name.trim() }, fresh);
const other = computed(
  () => !BACKGROUNDS.some(([, color]) => color === mine.background),
);
</script>

<template>
  <DialogBox
    class="wide making"
    :heading="fresh ? w.newTheme : w.changeThis(from.name)"
    :close="w.close"
    @close="close"
  >
    <div class="make">
      <div class="notes" role="group" :aria-label="w.withIt">
        <p class="over" aria-hidden="true">{{ w.withIt }}</p>
        <SmallSlide
          v-for="(n, i) in notes"
          :key="i"
          :note="n"
          :url-of="urlOf"
          :theme="drawn"
          :w="w"
        />
      </div>
      <div class="options">
        <label class="field">
          <span>{{ w.name }}</span>
          <input
            ref="name"
            v-model="mine.name"
            type="text"
            dir="auto"
            :aria-invalid="!!wrong || undefined"
            aria-describedby="wrong"
            @keydown.enter.prevent="save"
          />
        </label>
        <p v-if="wrong" id="wrong" class="wrong" role="alert">{{ wrong }}</p>
        <fieldset>
          <legend>{{ w.background }}</legend>
          <div class="swatches">
            <button
              v-for="[id, color] in BACKGROUNDS"
              :key="id"
              type="button"
              class="swatch"
              :aria-label="w.backgrounds[id]"
              :title="w.backgrounds[id]"
              :aria-pressed="mine.background === color"
              :style="{ background: color }"
              @click="mine.background = color"
            />
            <label class="other" :class="{ on: other }">
              <input v-model="mine.background" type="color" />
              {{ w.otherColor }}
            </label>
          </div>
        </fieldset>
        <fieldset>
          <legend>{{ w.whereColor }}</legend>
          <div class="seg">
            <button
              v-for="id in NOTES"
              :key="id"
              type="button"
              :aria-pressed="mine.notes === id"
              @click="mine.notes = id"
            >
              {{ w.where[id] }}
            </button>
          </div>
        </fieldset>
        <label class="field">
          <span>{{ w.titleFont }}</span>
          <select v-model="mine.font">
            <option v-for="id in FONT_KEYS" :key="id" :value="id">
              {{ FONTS[id].name }}
            </option>
          </select>
        </label>
        <fieldset>
          <legend>{{ w.wordSize }}</legend>
          <div class="seg">
            <button
              v-for="id in WORD_SIZES"
              :key="id"
              type="button"
              :aria-pressed="mine.size === id"
              @click="mine.size = id"
            >
              {{ w.wordSizes[id] }}
            </button>
          </div>
        </fieldset>
      </div>
    </div>
    <p v-if="refused" class="wrong" role="alert">{{ refused }}</p>
    <footer v-if="asked === 'close'">
      <p class="grow" role="alert">{{ w.saveChanges }}</p>
      <button type="button" class="quiet" @click="ask('')">
        {{ w.goOn }}
      </button>
      <button type="button" class="quiet" @click="emit('close')">
        {{ w.dontSave }}
      </button>
      <button ref="main" type="button" class="main" @click="save">
        {{ w.save }}
      </button>
    </footer>
    <footer v-else-if="asked === 'moved'">
      <p class="grow" role="alert">
        {{ now ? w.themeMoved(by, from.name) : w.themeGone(from.name) }}
      </p>
      <button type="button" class="quiet" @click="ask('')">
        {{ w.goOn }}
      </button>
      <button
        v-if="now"
        type="button"
        class="quiet"
        :disabled="busy"
        @click="send(false)"
      >
        {{ w.replaceTheirs }}
      </button>
      <button
        ref="main"
        type="button"
        class="main"
        :disabled="busy"
        @click="send(true)"
      >
        {{ w.saveAsNew }}
      </button>
    </footer>
    <footer v-else>
      <p class="grow muted">
        {{ !fresh && usedBy ? w.allChange(usedBy) : "" }}
      </p>
      <button type="button" class="quiet" @click="close">{{ w.cancel }}</button>
      <button
        type="button"
        class="main"
        :disabled="!length || busy"
        @click="save"
      >
        {{ w.save }}
      </button>
    </footer>
  </DialogBox>
</template>
