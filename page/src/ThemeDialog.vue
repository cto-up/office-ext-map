<script setup lang="ts">
import { computed } from "vue";
import DialogBox from "./DialogBox.vue";
import Icon from "./Icon.vue";
import type { Words } from "./i18n";
import { LIMIT, type NoteEl } from "./model";
import Pictures from "./Pictures.vue";
import SmallSlide from "./SmallSlide.vue";
import { THEMES, type Theme } from "./themes";
import type { UrlOf } from "./useImages";

/** The themes, each drawn with a note of the map: ours, then the team's. */
const props = defineProps<{
  map: string;
  note: NoteEl;
  /** Of an image, as NoteImage has it. */
  urlOf: UrlOf;
  own: Theme[];
  usedBy: (id: string) => number;
  chosen: string;
  w: Words;
}>();
const emit = defineEmits<{
  close: [];
  pick: [theme: string];
  make: [];
  edit: [theme: Theme];
  remove: [theme: Theme];
}>();
const choices = computed(() => [
  ...THEMES.map((theme) => {
    const [label, hint] = props.w.builtIn[theme.id] as [string, string];
    return { id: theme.id as string, label, hint, theme: theme as Theme };
  }),
  ...props.own.map((theme) => ({
    id: theme.id,
    label: theme.name,
    hint: props.w.madeByTeam(props.usedBy(theme.id)),
    theme,
  })),
]);
const from = computed(
  () => choices.value.find((c) => c.id === props.chosen)?.label ?? "",
);
const full = computed(() => props.own.length >= LIMIT.themes);
</script>

<template>
  <DialogBox
    class="wide"
    :heading="w.themeOf(map)"
    :close="w.close"
    @close="emit('close')"
  >
    <p class="muted">{{ w.themeHint }}</p>
    <Pictures
      class="large"
      :label="w.theme"
      :choices="choices"
      :chosen="chosen"
      @pick="(id) => emit('pick', id)"
    >
      <template #default="{ choice }">
        <SmallSlide :note="note" :theme="choice.theme" :url-of="urlOf" :w="w" />
      </template>
      <template #more="{ choice }">
        <div v-if="own.includes(choice.theme)" class="own">
          <button
            type="button"
            class="text"
            :aria-label="w.changeThis(choice.label)"
            @click="emit('edit', choice.theme)"
          >
            {{ w.changeIt }}
          </button>
          <button
            type="button"
            class="square"
            :aria-label="w.deleteThis(choice.label)"
            :title="w.deleteThis(choice.label)"
            @click="emit('remove', choice.theme)"
          >
            <Icon name="bin" />
          </button>
        </div>
      </template>
    </Pictures>
    <footer>
      <p id="about-new" class="grow muted">
        {{ full ? w.tooMany.themes : w.startsAs(from) }}
      </p>
      <button
        type="button"
        class="quiet"
        aria-describedby="about-new"
        :aria-disabled="full || undefined"
        @click="!full && emit('make')"
      >
        {{ w.newTheme }}
      </button>
    </footer>
  </DialogBox>
</template>
