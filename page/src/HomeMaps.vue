<script setup lang="ts">
import { computed, ref } from "vue";
import Icon from "./Icon.vue";
import type { Words } from "./i18n";
import { chars, LIMIT } from "./model";
import type { Maps } from "./useMaps";

/** The first map to make, or the maps there are. */
const props = defineProps<{
  maps: Maps;
  canEdit: boolean;
  w: Words;
  locale: string;
}>();
const emit = defineEmits<{
  open: [id: string];
  make: [];
  import: [];
  made: [id: string];
}>();
const { used } = props.maps;
const list = computed(() => props.maps.maps.value);

const name = ref("");
const refused = ref("");
const busy = ref(false);
async function first() {
  const n = chars(name.value.trim());
  if (!n || busy.value) return;
  if (n > LIMIT.name) return void (refused.value = props.w.tooMany.name(n));
  busy.value = true;
  const { id, why } = await props.maps.make(name.value);
  busy.value = false;
  refused.value = why ?? "";
  if (id) emit("made", id);
}
</script>

<template>
  <div class="home">
    <div v-if="!list.length" class="start">
      <h1>{{ w.startTitle }}</h1>
      <p class="muted">{{ w.startText }}</p>
      <template v-if="canEdit">
        <label class="field">
          <span>{{ w.about }}</span>
          <input
            v-model="name"
            type="text"
            :placeholder="w.aboutExample"
            dir="auto"
            :aria-invalid="!!refused || undefined"
            aria-describedby="refused"
            @keydown.enter="first"
          />
        </label>
        <p id="refused" class="wrong" role="alert">{{ refused }}</p>
        <div class="acts">
          <button
            type="button"
            class="main"
            :disabled="!name.trim() || busy"
            @click="first"
          >
            {{ w.make }}
          </button>
          <button type="button" class="text" @click="emit('import')">
            {{ w.importFile }}
          </button>
        </div>
      </template>
      <p v-else>{{ w.readOnly }}</p>
    </div>
    <div v-else class="list">
      <header>
        <h1>{{ w.maps }}</h1>
        <div v-if="canEdit" class="acts">
          <button type="button" class="text" @click="emit('import')">
            {{ w.importFile }}
          </button>
          <button type="button" class="main" @click="emit('make')">
            <Icon name="plus" />{{ w.newMap }}
          </button>
        </div>
      </header>
      <p v-if="used >= LIMIT.warn" class="note" role="status">
        {{ w.room(Math.floor(used * 100)) }}
      </p>
      <ul>
        <li v-for="m in list" :key="m.id">
          <button type="button" class="row" @click="emit('open', m.id)">
            <Icon name="map" />
            <span class="grow">
              <span class="said" dir="auto">{{ m.name }}</span>
              <span class="muted small">{{
                w.size(maps.of(m.id).things.length, maps.of(m.id).arrows.length)
              }}</span>
            </span>
          </button>
        </li>
      </ul>
    </div>
  </div>
</template>
