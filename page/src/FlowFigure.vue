<script setup lang="ts">
import {
  computed,
  nextTick,
  onBeforeUnmount,
  onMounted,
  ref,
  useTemplateRef,
  watch,
} from "vue";
import type { Flow } from "./figures";
import { drawn, type Size } from "./flow";

/** Names joined by arrows, as boxes. Who cannot see them reads the arrows. */
const props = defineProps<{
  flow: Flow;
  /** The room there is, in pixels. */
  width: number;
  height: number;
}>();
const emit = defineEmits<{ drawn: [] }>();
const rulers = useTemplateRef<HTMLElement>("rulers");
/** In letters, so that they hold at any size of the words. */
const sizes = ref<{ boxes: Size[]; labels: Size[] } | null>(null);
function measure() {
  const el = rulers.value;
  if (!el?.isConnected) return;
  const px = parseFloat(getComputedStyle(el).fontSize);
  const of = (what: string) =>
    [...el.querySelectorAll<HTMLElement>(what)].map((e) => ({
      long: e.offsetWidth / px + 0.05,
      wide: e.offsetHeight / px + 0.05,
    }));
  sizes.value = { boxes: of(".f-box"), labels: of(".f-label") };
  void nextTick(() => emit("drawn"));
}
watch(
  () => props.flow,
  () => void nextTick(measure),
);
onMounted(() => {
  measure();
  document.fonts?.addEventListener("loadingdone", measure);
});
onBeforeUnmount(() =>
  document.fonts?.removeEventListener("loadingdone", measure),
);

const HEAD = 0.55;
/** From left to right, or from top to bottom: whichever is the larger. */
const best = computed(() => {
  const s = sizes.value;
  if (!s || s.boxes.length !== props.flow.boxes.length) return null;
  const labels = props.flow.arrows.map((a, i) =>
    a.label ? s.labels[i]! : null,
  );
  const turn = (z: Size): Size => ({ long: z.wide, wide: z.long });
  const [right, down] = [
    drawn(props.flow, s.boxes, labels),
    drawn(
      props.flow,
      s.boxes.map(turn),
      labels.map((l) => l && turn(l)),
    ),
  ];
  const scale = (w: number, h: number) =>
    Math.min(props.width / w, props.height / h);
  const isDown =
    scale(down.height, down.width) > scale(right.width, right.height);
  const d = isDown ? down : right;
  const xy = ([x, y]: [number, number]) =>
    (isDown ? [y, x] : [x, y]) as [number, number];
  const at = (z: { x: number; y: number; long: number; wide: number }) => {
    const [x, y] = xy([z.x, z.y]);
    const [w, h] = xy([z.long, z.wide]);
    return {
      left: `${x - w / 2}em`,
      top: `${y - h / 2}em`,
      width: `${w}em`,
      height: `${h}em`,
    };
  };
  const [width, height] = xy([d.width, d.height]);
  return {
    width,
    height,
    boxes: d.boxes.map(at),
    labels: d.labels.map((l) => l && at(l)),
    arrows: d.lines.map((line) => {
      const last = line.at(-1)!;
      const way = Math.sign(last[0] - line.at(-2)![0] || last[0] - line[0]![0]);
      const neck: [number, number] = [last[0] - way * HEAD, last[1]];
      const all = [...line.slice(0, -1), neck];
      return {
        path: all
          .map((p, i) => {
            if (!i) return `M${xy(p)}`;
            const mid = (all[i - 1]![0] + p[0]) / 2;
            return `C${xy([mid, all[i - 1]![1]])} ${xy([mid, p[1]])} ${xy(p)}`;
          })
          .join(""),
        head: [
          last,
          [neck[0], neck[1] - HEAD / 2],
          [neck[0], neck[1] + HEAD / 2],
        ]
          .map((p) => xy(p as [number, number]).join())
          .join(" "),
      };
    }),
  };
});
</script>

<template>
  <div class="figure f-flow">
    <ul class="sr">
      <li v-for="(a, i) in flow.arrows" :key="i">
        {{ flow.boxes[a.from] }} → {{ flow.boxes[a.to]
        }}{{ a.label ? `: ${a.label}` : "" }}
      </li>
    </ul>
    <div ref="rulers" class="f-rulers" aria-hidden="true">
      <span v-for="(b, i) in flow.boxes" :key="i" class="f-box">{{ b }}</span>
      <span v-for="(a, i) in flow.arrows" :key="i" class="f-label">{{
        a.label
      }}</span>
    </div>
    <div
      v-if="best"
      class="f-drawing"
      aria-hidden="true"
      :style="{
        '--fits': `${width / best.width}px`,
        width: `${best.width}em`,
        height: `${best.height}em`,
      }"
    >
      <svg :viewBox="`0 0 ${best.width} ${best.height}`">
        <template v-for="(a, i) in best.arrows" :key="i">
          <path :d="a.path" />
          <polygon :points="a.head" />
        </template>
      </svg>
      <span
        v-for="(b, i) in flow.boxes"
        :key="i"
        class="f-box"
        :class="{ line: sizes!.boxes[i]!.wide < 3 }"
        :style="best.boxes[i]"
        >{{ b }}</span
      >
      <template v-for="(l, i) in best.labels" :key="i">
        <span
          v-if="l"
          class="f-label"
          :class="{ line: sizes!.labels[i]!.wide < 2 }"
          :style="l"
          >{{ flow.arrows[i]!.label }}</span
        >
      </template>
    </div>
  </div>
</template>
