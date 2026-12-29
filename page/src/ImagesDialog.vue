<script setup lang="ts">
import { nextTick, useTemplateRef } from "vue";
import DialogBox from "./DialogBox.vue";
import type { Words } from "./i18n";
import Icon from "./Icon.vue";
import { isGallery } from "./layouts";
import { LIMIT, picturesOf, type NoteEl, type Picture } from "./model";
import NoteImage from "./NoteImage.vue";
import { IMAGE_TYPES, type UrlOf } from "./useImages";

/** The images of a note: what each shows, their order, and which it has. */
const props = defineProps<{
  note: NoteEl;
  /** Some are on their way. */
  sending: boolean;
  urlOf: UrlOf;
  w: Words;
}>();
const emit = defineEmits<{
  close: [];
  change: [pictures: Picture[]];
  files: [files: File[]];
}>();
const list = useTemplateRef<HTMLElement>("list");
const field = useTemplateRef<HTMLInputElement>("field");
const add = useTemplateRef<HTMLButtonElement>("add");

function describe(i: number, e: Event) {
  const alt = (e.target as HTMLInputElement).value.trim();
  const all = picturesOf(props.note);
  if (alt !== all[i]!.alt) {
    all[i] = { ...all[i]!, alt };
    emit("change", all);
  }
}
/** The focus goes with what was moved, on the same button. */
async function move(i: number, by: -1 | 1) {
  const all = picturesOf(props.note);
  const to = i + by;
  if (to < 0 || to >= all.length) return;
  [all[i], all[to]] = [all[to]!, all[i]!];
  emit("change", all);
  await nextTick();
  list.value?.children[to]
    ?.querySelector<HTMLElement>(by < 0 ? ".earlier" : ".later")
    ?.focus();
}
async function takeOff(i: number) {
  const all = picturesOf(props.note).filter((_, k) => k !== i);
  emit("change", all);
  if (!all.length) return emit("close");
  await nextTick();
  const next = list.value?.children[Math.min(i, all.length - 1)];
  (next?.querySelector<HTMLElement>("input") ?? add.value)?.focus();
}
function picked() {
  const files = [...(field.value!.files ?? [])];
  field.value!.value = "";
  if (files.length) emit("files", files);
}
</script>

<template>
  <DialogBox
    class="wide"
    :heading="w.images"
    :close="w.close"
    @close="emit('close')"
  >
    <p class="muted">
      {{ w.imagesHint }}
      <template v-if="isGallery(note.layout ?? '')">{{
        w.captionsHint
      }}</template>
      <template v-else-if="note.layout === 'people'">{{
        w.facesHint
      }}</template>
    </p>
    <ol ref="list" class="images">
      <li v-for="(p, i) in picturesOf(note)" :key="p.image">
        <span class="thumb">
          <NoteImage
            :alt="p.alt"
            :url="urlOf(p.image)"
            :can-edit="false"
            :w="w"
          />
        </span>
        <label class="field">
          <span
            >{{ w.nthImage(i + 1)
            }}<span class="sr">: {{ w.imageShows }}</span></span
          >
          <input
            type="text"
            dir="auto"
            :value="p.alt"
            :maxlength="LIMIT.alt"
            :placeholder="w.imageShows"
            @change="describe(i, $event)"
          />
        </label>
        <span class="does">
          <button
            type="button"
            class="square earlier"
            :aria-label="w.imageEarlier(i + 1)"
            :title="w.imageEarlier(i + 1)"
            :aria-disabled="!i || undefined"
            @click="move(i, -1)"
          >
            <Icon name="down" />
          </button>
          <button
            type="button"
            class="square later"
            :aria-label="w.imageLater(i + 1)"
            :title="w.imageLater(i + 1)"
            :aria-disabled="i === picturesOf(note).length - 1 || undefined"
            @click="move(i, 1)"
          >
            <Icon name="down" />
          </button>
          <button
            type="button"
            class="square"
            :aria-label="w.imageOff(i + 1)"
            :title="w.imageOff(i + 1)"
            @click="takeOff(i)"
          >
            <Icon name="bin" />
          </button>
        </span>
      </li>
    </ol>
    <footer>
      <p class="muted small grow" role="status">
        {{ sending ? w.addingImage : w.imageCount(picturesOf(note).length) }}
      </p>
      <button ref="add" type="button" class="quiet" @click="field?.click()">
        {{ w.addMore }}
      </button>
      <button type="button" class="main" @click="emit('close')">
        {{ w.imagesDone }}
      </button>
      <input
        ref="field"
        type="file"
        multiple
        hidden
        :accept="IMAGE_TYPES.join()"
        :aria-label="w.addMoreImages"
        @change="picked"
      />
    </footer>
  </DialogBox>
</template>
