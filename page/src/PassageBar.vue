<script setup lang="ts">
import {
  computed,
  onBeforeUnmount,
  onMounted,
  shallowRef,
  useTemplateRef,
} from "vue";
import Icon from "./Icon.vue";
import type { Words } from "./i18n";
import { chars, LIMIT } from "./model";
import { inText, passageOf, piecesOf } from "./passage";

/** What is done with the words chosen in an open page. */
const props = defineProps<{
  /** Where the text is read, and what this bar is placed in. */
  body: HTMLElement;
  w: Words;
}>();
const emit = defineEmits<{ pull: [what: "note" | "page", words: string] }>();

const HIGH = 56;
const chosen = shallowRef<{ words: string; x: number; y: number } | null>(null);
const tooMany = computed(() => {
  const n = chars(chosen.value?.words ?? "");
  return n > LIMIT.note ? n : 0;
});

const text = () => props.body.querySelector(".office-text");
function rangeNow(): Range | null {
  const s = document.getSelection();
  const root = text();
  return s?.rangeCount && root ? inText(root, s.getRangeAt(0)) : null;
}
let pressed = false;
let later = 0;
function look() {
  const range = rangeNow();
  const rects = range && [...range.getClientRects()].filter((r) => r.width);
  if (!range || !rects?.length) return void (chosen.value = null);
  const words = passageOf(text()!, range);
  if (!words) return void (chosen.value = null);
  const sheet = props.body.offsetParent!;
  const at = sheet.getBoundingClientRect();
  const k = at.width / (sheet as HTMLElement).offsetWidth || 1;
  const top = props.body.offsetTop + 8;
  const low = props.body.offsetTop + props.body.clientHeight - HIGH;
  const under = (rects.at(-1)!.bottom - at.top) / k + 8;
  const above = (rects[0]!.top - at.top) / k - HIGH - 4;
  const y = under <= low ? under : above >= top ? above : low;
  const x = (rects.at(-1)!.left - at.left) / k;
  chosen.value = {
    words,
    x: Math.max(8, Math.min(x, (sheet as HTMLElement).offsetWidth - 300)),
    y: Math.max(top, y),
  };
}
/** Once it is chosen, not at each letter on the way. */
function changed() {
  clearTimeout(later);
  // Safari lets go of what is chosen when a button takes the focus.
  if (root.value?.contains(document.activeElement)) return;
  if (!rangeNow()) {
    chosen.value = null;
    piece = null;
  } else if (!pressed) later = window.setTimeout(look, 120);
}
const press = () => (pressed = true);
function release() {
  if (!pressed) return;
  pressed = false;
  changed();
}

/** By key, one paragraph, entry or row after the other. */
let piece: { from: number; to: number } | null = null;
function byPiece(down: boolean): boolean {
  const pieces = piecesOf(text() ?? props.body);
  if (!pieces.length || (rangeNow() && !piece)) return false;
  if (piece)
    piece.to = Math.max(
      0,
      Math.min(pieces.length - 1, piece.to + (down ? 1 : -1)),
    );
  else {
    const top = props.body.getBoundingClientRect().top;
    const seen = pieces.findIndex((p) => p.getBoundingClientRect().top >= top);
    const from = seen < 0 ? pieces.length - 1 : seen;
    piece = { from, to: from };
  }
  const { from, to } = piece;
  const range = document.createRange();
  range.setStartBefore(pieces[Math.min(from, to)]!);
  range.setEndAfter(pieces[Math.max(from, to)]!);
  const s = document.getSelection()!;
  s.removeAllRanges();
  s.addRange(range);
  pieces[to]!.scrollIntoView({ block: "nearest" });
  return true;
}
const root = useTemplateRef<HTMLElement>("root");
function clear() {
  document.getSelection()?.removeAllRanges();
  chosen.value = null;
  piece = null;
  props.body.focus({ preventScroll: true });
}
function key(e: KeyboardEvent) {
  if (e.metaKey || e.ctrlKey || e.altKey) return;
  // What was just chosen may not have been read yet.
  if (e.key === "Enter" && e.target === props.body && chosen.value) {
    clearTimeout(later);
    look();
  }
  const done =
    e.shiftKey && (e.key === "ArrowDown" || e.key === "ArrowUp")
      ? byPiece(e.key === "ArrowDown")
      : e.key === "Escape" && chosen.value
        ? (clear(), true)
        : e.key === "Enter" && chosen.value && e.target === props.body
          ? (root.value?.querySelector<HTMLElement>("button:enabled")?.focus(),
            true)
          : false;
  if (!done) return;
  e.preventDefault();
  e.stopPropagation();
}
function pull(what: "note" | "page") {
  const { words } = chosen.value!;
  clear();
  emit("pull", what, words);
}
/** Dragged out of the page, it is a note. */
function drag(e: DragEvent) {
  const range = rangeNow();
  if (!range || !e.dataTransfer) return;
  const words = passageOf(text()!, range);
  if (!words || chars(words) > LIMIT.note) return;
  e.dataTransfer.setData(PASSAGE, words);
  e.dataTransfer.effectAllowed = "copy";
}

onMounted(() => {
  document.addEventListener("selectionchange", changed);
  props.body.addEventListener("pointerdown", press);
  window.addEventListener("pointerup", release);
  window.addEventListener("pointercancel", release);
  window.addEventListener("dragend", release);
  props.body.addEventListener("scroll", changed, { passive: true });
  props.body.addEventListener("keydown", key);
  props.body.addEventListener("dragstart", drag);
});
onBeforeUnmount(() => {
  clearTimeout(later);
  document.removeEventListener("selectionchange", changed);
  props.body.removeEventListener("pointerdown", press);
  window.removeEventListener("pointerup", release);
  window.removeEventListener("pointercancel", release);
  window.removeEventListener("dragend", release);
  props.body.removeEventListener("scroll", changed);
  props.body.removeEventListener("keydown", key);
  props.body.removeEventListener("dragstart", drag);
});
</script>

<script lang="ts">
/** What a passage is called while it is dragged. */
export const PASSAGE = "text/x-map-passage";
</script>

<template>
  <!-- A press leaves what is chosen as it is. -->
  <div
    v-if="chosen"
    ref="root"
    class="passage"
    role="group"
    :aria-label="w.passage"
    :style="{ left: `${chosen.x}px`, top: `${chosen.y}px` }"
    @mousedown.prevent
    @keydown="key"
  >
    <button
      type="button"
      class="text"
      :disabled="!!tooMany"
      :aria-describedby="tooMany ? 'passage-long' : undefined"
      @click="pull('note')"
    >
      <Icon name="note" />{{ w.note }}
    </button>
    <button type="button" class="text" @click="pull('page')">
      <Icon name="page" />{{ w.newPage }}
    </button>
    <p v-if="tooMany" id="passage-long" class="muted small">
      {{ w.passageLong(tooMany) }}
    </p>
  </div>
  <p class="sr" role="status">{{ chosen ? w.passageChosen : "" }}</p>
</template>
