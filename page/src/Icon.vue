<script lang="ts">
import type { NoteIcon } from "./model";
import { NOTE_DRAWINGS } from "./noteIcons";

/** Map's own buttons and things. */
const PATHS = {
  play: "M7 4.500v15l12-7.500z",
  before: "M15 6l-6 6 6 6",
  after: "M9 6l6 6-6 6",
  page: "M14 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8zM14 3v5h5M9 13h6M9 17h4",
  card: "M5 4h14a1 1 0 0 1 1 1v14a1 1 0 0 1-1 1H5a1 1 0 0 1-1-1V5a1 1 0 0 1 1-1zM8.5 12l2.5 2.5 4.5-5",
  note: "M5 4h14a1 1 0 0 1 1 1v9l-6 6H5a1 1 0 0 1-1-1V5a1 1 0 0 1 1-1zM14 20v-6h6",
  group: "M4 5h16v14H4zM7.5 9h4v4h-4zM13 12h3.5v3.5H13z",
  arrow: "M6 18L18 6M9 6h9v9",
  reverse: "M4 8h14M14 4l4 4-4 4M20 16H6M10 12l-4 4 4 4",
  bin: "M4 7h16M9 7V4h6v3M6 7l1 13h10l1-13M10 11v5M14 11v5",
  lock: "M6 11h12v9H6zM9 11V8a3 3 0 0 1 6 0v3",
  select: "M5 4l5.5 15 2.3-6.2L19 10.500z",
  undo: "M9 14L4 9l5-5M4 9h10a6 6 0 0 1 0 12h-3",
  redo: "M15 14l5-5-5-5M20 9H10a6 6 0 0 0 0 12h3",
  plus: "M12 5v14M5 12h14",
  minus: "M5 12h14",
  fit: "M4 9V4h5M15 4h5v5M20 15v5h-5M9 20H4v-5",
  more: "M5 12h.01M12 12h.01M19 12h.01",
  down: "M6 9l6 6 6-6",
  close: "M6 6l12 12M18 6L6 18",
  find: "M11 4a7 7 0 1 0 0 14 7 7 0 0 0 0-14zM20 20l-4-4",
  map: "M4 5h7v5H4zM13 14h7v5h-7zM7.500 10v6.500H13",
  submap: "M4 5h16v14H4zM7 8h4v3H7zM13 13h4v3h-4zM9 11v3.500h4",
  links:
    "M18 8a2.500 2.500 0 1 0 0-5 2.500 2.500 0 0 0 0 5zM6 14.500a2.500 2.500 0 1 0 0-5 2.500 2.500 0 0 0 0 5zM18 21a2.500 2.500 0 1 0 0-5 2.500 2.500 0 0 0 0 5zM8.200 10.800l7.600-4.200M8.200 13.200l7.600 4.200",
  outline: "M9 6h11M9 12h11M9 18h11M4.500 6h.01M4.500 12h.01M4.500 18h.01",
  refresh: "M20 11a8 8 0 1 0-2.300 6.300M20 5v6h-6",
  bold: "M7 4.500h6a3.700 3.700 0 0 1 0 7.500H7zM7 12h7a3.700 3.700 0 0 1 0 7.500H7z",
  boxes: "M4 4.500h5v5H4zM4 14.500h5v5H4zM13 7h7M13 17h7",
  table: "M4 5h16v14H4zM4 10h16M12 5v14",
  link: "M10 14a4 4 0 0 0 5.700 0l3-3a4 4 0 0 0-5.700-5.700l-1 1M14 10a4 4 0 0 0-5.700 0l-3 3a4 4 0 0 0 5.700 5.700l1-1",
  layout: "M4 4.500h16v15H4zM4 10h16M11 10v9.500",
  image:
    "M4 5h16v14H4zM8.500 11a1.500 1.500 0 1 0 0-3 1.500 1.500 0 0 0 0 3zM4.500 18l5-4.500 3 2.500 3.500-3.500 4 4",
  icon: "M12 3a9 9 0 1 0 0 18 9 9 0 0 0 0-18zM9 9.500h.01M15 9.500h.01M8.500 14c1 1.300 2.200 2 3.500 2s2.500-.7 3.500-2",
} as const;
export type IconName = keyof typeof PATHS | NoteIcon;
const drawingOf = (name: IconName) =>
  name in PATHS
    ? ([["path", { d: PATHS[name as keyof typeof PATHS] }]] as const)
    : NOTE_DRAWINGS[name as NoteIcon];
</script>

<script setup lang="ts">
defineProps<{ name: IconName }>();
</script>

<template>
  <svg
    viewBox="0 0 24 24"
    aria-hidden="true"
    class="icon-svg"
    :class="{ dots: name === 'more' || name === 'outline' }"
  >
    <component
      :is="tag"
      v-for="([tag, attrs], i) in drawingOf(name)"
      :key="i"
      v-bind="attrs"
    />
  </svg>
</template>
