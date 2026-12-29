<script setup lang="ts">
import { computed } from "vue";
import { asOpened } from "./closeUp";
import { unionOf, type Box, type Thing } from "./model";

/** A map seen from afar, as it is when one opens it. */
const props = defineProps<{ things: Thing[] }>();

const seen = computed(() => asOpened(props.things));
const box = computed(() => {
  const { x, y, w, h } = unionOf(seen.value.map((s) => s.box));
  return `${x} ${y} ${w} ${h}`;
});
const rect = ({ x, y, w, h }: Box) => `M${x} ${y}h${w}v${h}h${-w}z`;
const colorOf = (t: Thing) =>
  "color" in t && t.color ? `c-${t.color}` : "plain";
const areas = computed(() =>
  seen.value
    .filter(({ t }) => t.type === "group")
    .sort((a, b) => b.box.w * b.box.h - a.box.w * a.box.h)
    .map(({ t, box }) => ({
      id: t.id,
      of: [colorOf(t), t.type === "group" && t.folded ? "full" : "area"],
      d: rect(box),
    })),
);
/** One drawing for all those of a colour: a map may hold hundreds. */
const rest = computed(() => {
  const by = new Map<string, string>();
  for (const { t, box } of seen.value)
    if (t.type !== "group")
      by.set(colorOf(t), (by.get(colorOf(t)) ?? "") + rect(box));
  return [...by].map(([color, d]) => ({ color, d }));
});
</script>

<template>
  <svg class="map-picture" :viewBox="box" aria-hidden="true">
    <path v-for="a in areas" :key="a.id" :class="a.of" :d="a.d" />
    <path
      v-for="r in rest"
      :key="r.color"
      :class="[r.color, 'full']"
      :d="r.d"
    />
  </svg>
</template>
