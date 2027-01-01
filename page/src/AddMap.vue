<script setup lang="ts">
import { computed, onMounted, ref, useTemplateRef } from "vue";
import DialogBox from "./DialogBox.vue";
import Icon from "./Icon.vue";
import type { Words } from "./i18n";
import type { MapEl } from "./model";
import { plain } from "./words";

/** One of the team's maps, or a new one: to show on this one, or for a card. */
const props = defineProps<{
  /** Those of the team, but this one. */
  maps: MapEl[];
  holds: (id: string) => string;
  onMap: (id: string) => boolean;
  refused: string;
  /** What is asked, in place of a map to add to this one. */
  heading?: string;
  /** Only to choose among those. */
  only?: boolean;
  w: Words;
}>();
const emit = defineEmits<{
  close: [];
  add: [map: MapEl];
  make: [name: string];
}>();

const name = ref("");
const field = useTemplateRef<HTMLInputElement>("field");
onMounted(() => field.value?.focus());
const said = computed(() => name.value.trim());
const found = computed(() =>
  props.maps.filter((m) => plain(m.name).includes(plain(said.value))),
);
const same = computed(() =>
  props.maps.some((m) => plain(m.name) === plain(said.value)),
);
/** The first that can be added, or a new one. */
function enter() {
  const first = found.value.find((m) => !props.onMap(m.id));
  if (!said.value) return;
  if (first) emit("add", first);
  else if (!same.value && !props.only) emit("make", said.value);
}
</script>

<template>
  <DialogBox
    :heading="heading ?? w.addMap"
    :close="w.close"
    class="add"
    @close="emit('close')"
  >
    <label class="find">
      <Icon name="find" />
      <input
        ref="field"
        v-model="name"
        type="text"
        :aria-label="only ? w.findOne : w.findMap"
        :placeholder="only ? w.findOne : w.findMap"
        dir="auto"
        :aria-invalid="!!refused || undefined"
        aria-describedby="map-refused"
        @keydown.enter.prevent="enter"
      />
    </label>
    <p id="map-refused" class="wrong" role="alert">{{ refused }}</p>
    <ul v-if="found.length" class="found" :aria-label="w.maps">
      <li v-for="m in found" :key="m.id">
        <button
          type="button"
          class="row"
          :disabled="onMap(m.id)"
          @click="emit('add', m)"
        >
          <Icon name="map" />
          <span class="grow">
            <span class="said" dir="auto">{{ m.name }}</span>
            <span class="muted small">{{ holds(m.id) }}</span>
          </span>
          <span v-if="onMap(m.id)" class="muted small">{{ w.onTheMap }}</span>
        </button>
      </li>
    </ul>
    <p v-else-if="!said" class="muted small">
      {{ heading ? w.firstMap : w.onlyMap }}
    </p>
    <footer v-if="said && !same && !only">
      <button type="button" class="main" @click="emit('make', said)">
        <Icon name="plus" />{{ w.makeMap(said) }}
      </button>
    </footer>
  </DialogBox>
</template>
