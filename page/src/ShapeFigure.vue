<script setup lang="ts">
import { computed } from "vue";
import { initials, wordsOf } from "./figures";
import Icon from "./Icon.vue";
import type { Picture } from "./model";
import type { Item, Part } from "./reading";
import SlideText from "./SlideText.vue";
import { columnStyle, toneOn, type Paint, type Tone } from "./themes";
import type { UrlOf } from "./useImages";

/** The entries of a list, in a shape that says how they hold together. */
const props = defineProps<{
  items: Item[];
  /** Of a matrix: what goes along it, and up it. */
  axes?: [Part, Part];
  shape:
    | (
        | "stats"
        | "timeline"
        | "matrix"
        | "steps"
        | "cycle"
        | "pyramid"
        | "iceberg"
        | "tree"
        | "decision"
      )
    | ("people" | "dialogue");
  paint: Paint;
  tones: (n: number) => Tone[];
  narrow: boolean;
  /** The photo of each person, if any. */
  faces?: (Picture | undefined)[];
  urlOf?: UrlOf;
  /** What a text needs, and does. */
  text: Omit<InstanceType<typeof SlideText>["$props"], "part">;
}>();
const n = computed(() => props.items.length);
const by = computed(() => props.tones(n.value));
const onArea = computed(() => columnStyle(props.paint.area, props.paint.ink));
const onMark = computed(() => {
  const { back, ink } = toneOn(props.paint.mark);
  return columnStyle(back, ink);
});

/** Its name is under it: said of it too, it would be heard twice. */
const altOf = (item: Item, { alt }: Picture) =>
  alt.trim().toLowerCase() === wordsOf(item.head).toLowerCase() ? "" : alt;
/** Of the longest number, for all to be of one size. */
const long = computed(() =>
  Math.max(4, ...props.items.map((i) => [...wordsOf(i.head)].length)),
);
/** With more, they are above the line and below it in turn. */
const ON_ONE_SIDE = 4;
const inTurn = computed(() => !props.narrow && n.value > ON_ONE_SIDE);

const across = computed(() => {
  if (props.narrow) return 1;
  if (props.shape === "people") return n.value < 4 ? n.value : 4;
  return n.value < 5 ? n.value : 3;
});

/** Half of what is on each side of an iceberg, from the top of the water. */
const SIDES = [
  [0.1, 0.87],
  [0.02, 0.97],
  [0.07, 0.93],
  [0.13, 0.95],
  [0.2, 0.8],
  [0.34, 0.68],
  [0.45, 0.56],
] as const;
function sideAt(t: number) {
  const at = Math.min(t, 0.9999) * (SIDES.length - 1);
  const [a, b] = [SIDES[Math.floor(at)]!, SIDES[Math.floor(at) + 1]!];
  return [0, 1].map((k) => a[k]! + (b[k]! - a[k]!) * (at % 1)) as [
    number,
    number,
  ];
}
const pc = (x: number, y: number) =>
  `${(x * 100).toFixed(1)}% ${(y * 100).toFixed(1)}%`;
function slab(i: number) {
  const background = by.value[i]!.back;
  if (props.shape === "pyramid") {
    const [a, b] = [i / n.value / 2, (i + 1) / n.value / 2];
    return {
      background,
      clipPath: `polygon(${pc(0.5 - a, 0)}, ${pc(0.5 + a, 0)}, ${pc(0.5 + b, 1)}, ${pc(0.5 - b, 1)})`,
    };
  }
  if (!i)
    return {
      background,
      clipPath: `polygon(${pc(0.52, 0.05)}, ${pc(0.62, 0.4)}, ${pc(0.69, 0.34)}, ${pc(0.82, 1)}, ${pc(0.2, 1)}, ${pc(0.31, 0.52)}, ${pc(0.39, 0.58)})`,
    };
  const under = n.value - 1;
  const steps = [0, 1, 2, 3, 4].map((j) => j / 4);
  const at = steps.map((t) => sideAt((i - 1 + t) / under));
  return {
    background,
    clipPath: `polygon(${[
      ...steps.map((t, j) => pc(at[j]![0], t)),
      ...steps.map((t, j) => pc(at[j]![1], t)).reverse(),
    ].join()})`,
  };
}

/** The places of a cycle, and the arrows from one to the next. */
const R = 36;
const point = (a: number, r = R): [number, number] => [
  50 + r * Math.sin(a),
  50 - r * Math.cos(a),
];
const ring = computed(() =>
  props.items.map((_, i) => {
    const step = (2 * Math.PI) / n.value;
    const space = 0.34;
    const [a, b] = [i * step + space, (i + 1) * step - space - 0.12];
    const [x1, y1] = point(a);
    const [x2, y2] = point(b);
    const tip = point(b + 0.14);
    const [l, r] = [point(b, R - 4.5), point(b, R + 4.5)];
    return {
      at: point(i * step),
      arc: `M${x1} ${y1}A${R} ${R} 0 0 1 ${x2} ${y2}`,
      head: `${tip} ${l} ${r}`,
    };
  }),
);

/** The first who speaks is on one side, everybody else on the other. */
const first = computed(() => wordsOf(props.items[0]!.head).toLocaleLowerCase());
const isFirst = (i: Item) =>
  wordsOf(i.head).toLocaleLowerCase() === first.value;
</script>

<template>
  <ol
    v-if="shape === 'steps' || shape === 'people'"
    class="figure"
    :class="`f-${shape}`"
    :style="{ '--across': across }"
  >
    <li v-for="(item, i) in items" :key="i">
      <img
        v-if="faces?.[i] && urlOf?.(faces[i].image)"
        class="f-disc f-face"
        :src="urlOf(faces[i].image)!"
        :alt="altOf(item, faces[i])"
        decoding="async"
        draggable="false"
      />
      <span v-else class="f-disc" aria-hidden="true">{{
        shape === "people" ? initials(wordsOf(item.head)) : i + 1
      }}</span>
      <div class="f-says">
        <SlideText class="f-name" :part="item.head" v-bind="text" />
        <SlideText v-if="item.rest" :part="item.rest" v-bind="text" />
      </div>
    </li>
  </ol>

  <ul
    v-else-if="shape === 'stats'"
    class="figure f-stats"
    :style="{ '--across': narrow ? 1 : n, '--long': long }"
  >
    <li v-for="(item, i) in items" :key="i">
      <SlideText class="f-count" :part="item.head" v-bind="text" />
      <SlideText v-if="item.rest" :part="item.rest" v-bind="text" />
    </li>
  </ul>

  <ol
    v-else-if="shape === 'timeline'"
    class="figure f-timeline"
    :class="{ 'f-in-turn': inTurn }"
    :style="{ '--across': narrow ? 1 : inTurn ? n + 1 : n }"
  >
    <li v-for="(item, i) in items" :key="i" :style="{ '--nth': i + 1 }">
      <SlideText class="f-name" :part="item.head" v-bind="text" />
      <SlideText v-if="item.rest" :part="item.rest" v-bind="text" />
    </li>
  </ol>

  <div
    v-else-if="shape === 'matrix'"
    class="figure f-matrix"
    :class="{ 'f-axes': axes }"
  >
    <template v-if="axes">
      <SlideText class="f-up" :part="axes[1]" v-bind="text" />
      <SlideText class="f-along" :part="axes[0]" v-bind="text" />
    </template>
    <ul>
      <li v-for="(item, i) in items" :key="i" :style="onArea">
        <svg v-if="narrow" viewBox="0 0 22 22" aria-hidden="true">
          <rect
            v-for="k in 4"
            :key="k"
            :class="{ on: k === i + 1 }"
            :x="k % 2 ? 1 : 12"
            :y="k < 3 ? 1 : 12"
            width="9"
            height="9"
          />
        </svg>
        <div>
          <SlideText class="f-name" :part="item.head" v-bind="text" />
          <SlideText v-if="item.rest" :part="item.rest" v-bind="text" />
        </div>
      </li>
    </ul>
  </div>

  <div v-else-if="shape === 'cycle'" class="figure f-cycle f-split">
    <div class="f-round" aria-hidden="true">
      <svg viewBox="0 0 100 100">
        <template v-for="(p, i) in ring" :key="i">
          <path class="f-arc" :d="p.arc" />
          <polygon class="f-head" :points="p.head" />
          <circle class="f-node" :cx="p.at[0]" :cy="p.at[1]" r="9.5" />
          <text class="f-in-node" :x="p.at[0]" :y="p.at[1]">{{ i + 1 }}</text>
        </template>
      </svg>
    </div>
    <ol class="f-facts">
      <li v-for="(item, i) in items" :key="i">
        <span class="f-nth" aria-hidden="true">{{ i + 1 }}</span>
        <div>
          <SlideText class="f-name" :part="item.head" v-bind="text" />
          <SlideText v-if="item.rest" :part="item.rest" v-bind="text" />
        </div>
      </li>
    </ol>
  </div>

  <ol
    v-else-if="shape === 'pyramid' || shape === 'iceberg'"
    class="figure f-stack"
    :class="`f-${shape}`"
  >
    <li
      v-for="(item, i) in items"
      :key="i"
      :style="shape === 'iceberg' && i ? onArea : undefined"
    >
      <span class="f-slab" aria-hidden="true" :style="slab(i)" />
      <div class="f-beside">
        <SlideText class="f-name" :part="item.head" v-bind="text" />
        <SlideText v-if="item.rest" :part="item.rest" v-bind="text" />
      </div>
    </li>
  </ol>

  <ul v-else-if="shape === 'tree'" class="figure f-tree">
    <li v-for="(a, i) in items" :key="i">
      <div class="f-leaf" :style="onMark">
        <SlideText class="f-name" :part="a.head" v-bind="text" />
        <SlideText v-if="a.rest" :part="a.rest" v-bind="text" />
      </div>
      <ul v-if="a.items.length">
        <li v-for="(b, j) in a.items" :key="j">
          <div class="f-leaf" :style="onArea">
            <SlideText class="f-name" :part="b.head" v-bind="text" />
            <SlideText v-if="b.rest" :part="b.rest" v-bind="text" />
          </div>
          <ul v-if="b.items.length">
            <li v-for="(c, k) in b.items" :key="k">
              <div class="f-leaf f-last">
                <SlideText class="f-name" :part="c.head" v-bind="text" />
                <SlideText v-if="c.rest" :part="c.rest" v-bind="text" />
              </div>
            </li>
          </ul>
        </li>
      </ul>
    </li>
  </ul>

  <ul v-else-if="shape === 'decision'" class="figure f-decision">
    <li v-for="(item, i) in items" :key="i">
      <SlideText
        class="f-name"
        :style="onArea"
        :part="item.head"
        v-bind="text"
      />
      <Icon name="after" />
      <SlideText v-if="item.rest" :part="item.rest" v-bind="text" />
    </li>
  </ul>

  <ul v-else class="figure f-dialogue">
    <li
      v-for="(item, i) in items"
      :key="i"
      :class="{ 'f-other': !isFirst(item) }"
    >
      <SlideText class="f-who" :part="item.head" v-bind="text" />
      <SlideText
        v-if="item.rest"
        class="f-bubble"
        :style="isFirst(item) ? onArea : onMark"
        :part="item.rest"
        v-bind="text"
      />
    </li>
  </ul>
</template>
