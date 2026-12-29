<script setup lang="ts">
import { computed, ref } from "vue";
import { ticksOf, type Chart, type ChartData, type Series } from "./figures";
import type { Words } from "./i18n";
import type { Tone } from "./themes";

/** A table of a note as a chart. Who cannot see it reads the table. */
const props = defineProps<{
  data: ChartData;
  chart: Chart;
  tones: (n: number) => Tone[];
  narrow: boolean;
  w: Words;
}>();
const n = computed(() => props.data.names.length);
const one = computed(() => props.data.series[0]!);
const by = computed(() => props.tones(n.value));

const stacked = computed(() =>
  props.data.names.map((_, i) =>
    props.data.series.reduce((sum, s) => sum + (s.values[i] ?? 0), 0),
  ),
);
const ticks = computed(() => {
  const all = props.data.series
    .flatMap((s) => s.values)
    .filter((v): v is number => v !== null);
  const [low, high] = [Math.min(...all), Math.max(...all)];
  if (props.chart === "area") return ticksOf(0, Math.max(...stacked.value));
  // Lines that are all far from 0 are flat when it is there.
  if (props.chart === "lines" && low > high / 2) return ticksOf(low, high);
  return ticksOf(Math.min(0, low), Math.max(0, high));
});
const from = computed(() => ticks.value[0]!);
const to = computed(() => ticks.value.at(-1)!);
const up = (v: number) => ((v - from.value) / (to.value - from.value)) * 100;
const along = (i: number) => ((i + 0.5) / n.value) * 100;
const numbers = computed(
  () =>
    new Intl.NumberFormat(props.w.language, { maximumFractionDigits: 2 })
      .format,
);
const saidOf = (v: number) => {
  const { before, after, scale } = props.data.unit;
  const sign = v < 0 ? "−" : "";
  return `${sign}${before}${numbers.value(Math.abs(v) / scale)}${after}`;
};

// ---- Bars
/** The longest value, in letters. */
const longest = computed(
  () =>
    Math.max(
      ...props.data.series.flatMap((s) => s.said.map((v) => [...v].length)),
    ) * 0.62,
);
const signed = computed(() => from.value < 0);
function bar(s: Series, i: number) {
  const v = s.values[i] ?? 0;
  const [a, b] = [up(Math.min(0, v)), up(Math.max(0, v))];
  return { left: `${a}%`, width: `${b - a}%` };
}
const tip = (s: Series, i: number) =>
  (s.values[i] ?? 0) < 0
    ? { right: `calc(${100 - up(s.values[i]!)}% + 0.35em)` }
    : { left: `calc(${up(s.values[i] ?? 0)}% + 0.35em)` };

// ---- Lines and areas
const path = (s: Series) =>
  s.values
    .map((v, i) =>
      v === null
        ? ""
        : `${i && s.values[i - 1] !== null ? "L" : "M"}${along(i)} ${100 - up(v)}`,
    )
    .join("");
/** Many dots would hide the lines; one with nothing beside it is only a dot. */
const dotted = computed(() => n.value <= (props.narrow ? 8 : 14));
const alone = ({ values }: Series, i: number) =>
  (values[i - 1] ?? null) === null && (values[i + 1] ?? null) === null;
/** What is between a series and those under it. */
const bands = computed(() => {
  let under = props.data.names.map(() => 0);
  return props.data.series.map((s) => {
    const over = under.map((u, i) => u + (s.values[i] ?? 0));
    const at = (all: number[]) =>
      all.map((v, i) => `${along(i)}% ${100 - up(v)}%`);
    const clipPath = `polygon(${[...at(over), ...at(under).reverse()].join()})`;
    under = over;
    return { clipPath };
  });
});
/** A name in so many, when they would touch: in letters, of what there is. */
const every = computed(() => {
  const long = Math.max(...props.data.names.map((s) => [...s].length));
  const each = Math.min(long, 14) * 0.52 + 0.8;
  return Math.ceil((n.value * each) / (props.narrow ? 11 : 30));
});
const marks = computed(() =>
  props.data.names.flatMap((name, i) =>
    i % every.value === 0 && i + every.value / 2 < n.value ? [{ name, i }] : [],
  ),
);
const at = ref(-1);
function look(e: PointerEvent) {
  const box = (e.currentTarget as HTMLElement).getBoundingClientRect();
  const i = Math.floor(((e.clientX - box.left) / box.width) * n.value);
  at.value = Math.min(n.value - 1, Math.max(0, i));
}

// ---- Round ones
const total = computed(() =>
  one.value.values.reduce<number>((a, v) => a + (v ?? 0), 0),
);
const slices = computed(() => {
  let start = 0;
  return one.value.values.map((v) => {
    const share = ((v ?? 0) / total.value) * 100;
    const slice = { start, share };
    start += share;
    return slice;
  });
});
/** Its length, less the space between two. */
const dash = (share: number) =>
  `${share && Math.max(share < 100 ? share - 0.8 : 100, 0.3)} 200`;
const spoke = (i: number, r: number) => {
  const a = (i / n.value) * 2 * Math.PI - Math.PI / 2;
  return `${(50 + r * Math.cos(a)).toFixed(2)},${(50 + r * Math.sin(a)).toFixed(2)}`;
};
const ring = (r: number) =>
  props.data.names.map((_, i) => spoke(i, r)).join(" ");
const web = (s: Series) =>
  s.values.map((v, i) => spoke(i, (up(v ?? 0) / 100) * 38)).join(" ");

// ---- Funnel
const widest = computed(() => Math.max(...one.value.values.map((v) => v ?? 0)));
function slab(i: number) {
  const half = (j: number) =>
    Math.max(1.5, ((one.value.values[j] ?? 0) / widest.value) * 50);
  const [a, b] = [half(i), half(Math.min(i + 1, n.value - 1))];
  return {
    clipPath: `polygon(${50 - a}% 0, ${50 + a}% 0, ${50 + b}% 100%, ${50 - b}% 100%)`,
    background: by.value[i]!.back,
  };
}
</script>

<template>
  <div class="figure" :class="`f-${chart}`">
    <table class="sr">
      <thead>
        <tr>
          <th v-if="data.title" scope="col">{{ data.title }}</th>
          <td v-else />
          <component
            :is="s.name ? 'th' : 'td'"
            v-for="(s, k) in data.series"
            :key="k"
            :scope="s.name ? 'col' : undefined"
          >
            {{ s.name }}
          </component>
        </tr>
      </thead>
      <tbody>
        <tr v-for="(name, i) in data.names" :key="i">
          <th scope="row">{{ name }}</th>
          <td v-for="(s, k) in data.series" :key="k">{{ s.said[i] }}</td>
        </tr>
      </tbody>
    </table>
    <p
      v-if="data.title || data.series.some((s) => s.name)"
      class="f-legend"
      aria-hidden="true"
    >
      <span v-if="data.title">{{ data.title }}</span>
      <template v-for="(s, k) in data.series" :key="k">
        <span v-if="s.name">
          <i
            v-if="data.series.length > 1"
            :class="[
              `key-${k}`,
              { 'f-line': chart === 'lines' || chart === 'radar' },
            ]"
          />{{ s.name }}
        </span>
      </template>
    </p>

    <div
      v-if="chart === 'bars'"
      class="f-rows"
      aria-hidden="true"
      :style="{
        '--after': `${longest + 0.6}em`,
        '--before': signed ? `${longest + 0.6}em` : '0em',
      }"
    >
      <div v-for="(name, i) in data.names" :key="i" class="f-row">
        <span class="f-name">{{ name }}</span>
        <div class="f-tracks" :style="{ '--zero': `${up(0)}%` }">
          <div v-for="(s, k) in data.series" :key="k" class="f-track">
            <span class="f-bar" :class="`key-${k}`" :style="bar(s, i)" />
            <span class="f-value" :style="tip(s, i)">{{
              s.said[i] || "–"
            }}</span>
          </div>
        </div>
      </div>
    </div>

    <div
      v-else-if="chart === 'lines' || chart === 'area'"
      class="f-plot"
      aria-hidden="true"
      :style="{
        '--axis': `${Math.max(...ticks.map((t) => saidOf(t).length)) * 0.58 + 0.6}em`,
      }"
    >
      <span
        v-for="t in ticks"
        :key="t"
        class="f-tick"
        :class="{ 'f-zero': t === 0 }"
        :style="{ bottom: `${up(t)}%` }"
        ><span>{{ saidOf(t) }}</span></span
      >
      <div class="f-field" @pointermove="look" @pointerleave="at = -1">
        <template v-if="chart === 'area'">
          <span
            v-for="(b, k) in bands"
            :key="k"
            class="f-band"
            :class="`key-${k}`"
            :style="b"
          />
        </template>
        <template v-else>
          <svg viewBox="0 0 100 100" preserveAspectRatio="none">
            <path
              v-for="(s, k) in data.series"
              :key="k"
              :class="`stroke-${k}`"
              :d="path(s)"
            />
          </svg>
          <template v-for="(s, k) in data.series" :key="k">
            <template v-for="(v, i) in s.values" :key="i">
              <i
                v-if="v !== null && (dotted || alone(s, i))"
                class="f-dot"
                :class="`key-${k}`"
                :style="{ left: `${along(i)}%`, bottom: `${up(v)}%` }"
              />
            </template>
          </template>
        </template>
        <template v-if="at >= 0">
          <i class="f-guide" :style="{ left: `${along(at)}%` }" />
          <div
            class="f-tip"
            :style="
              along(at) < 50
                ? { left: `calc(${along(at)}% + 0.6em)` }
                : { right: `calc(${100 - along(at)}% + 0.6em)` }
            "
          >
            <b>{{ data.names[at] }}</b>
            <span v-for="(s, k) in data.series" :key="k">
              {{ data.series.length > 1 ? `${s.name} ` : ""
              }}{{ s.said[at] || "–" }}
            </span>
          </div>
        </template>
      </div>
      <span
        v-for="m in marks"
        :key="m.i"
        class="f-under"
        :style="{ '--at': (m.i + 0.5) / n, '--of': every / n }"
        >{{ m.name }}</span
      >
    </div>

    <div v-else-if="chart === 'donut'" class="f-split" aria-hidden="true">
      <div class="f-round">
        <svg viewBox="0 0 100 100">
          <circle
            v-for="(s, i) in slices"
            :key="i"
            class="f-slice"
            cx="50"
            cy="50"
            r="37"
            pathLength="100"
            :stroke="by[i]!.back"
            :stroke-dasharray="dash(s.share)"
            :stroke-dashoffset="-s.start"
          />
        </svg>
      </div>
      <ul class="f-facts">
        <li v-for="(name, i) in data.names" :key="i">
          <!-- Which slice it is, for who cannot tell the tones apart. -->
          <svg class="f-which" viewBox="0 0 100 100">
            <circle class="f-slice f-rest" cx="50" cy="50" r="37" />
            <circle
              class="f-slice"
              cx="50"
              cy="50"
              r="37"
              pathLength="100"
              :stroke="by[i]!.back"
              :stroke-dasharray="dash(slices[i]!.share)"
              :stroke-dashoffset="-slices[i]!.start"
            />
          </svg>
          <span class="f-name">{{ name }}</span>
          <b>{{ one.said[i] }}</b>
        </li>
      </ul>
    </div>

    <div v-else-if="chart === 'radar'" class="f-split" aria-hidden="true">
      <div class="f-round">
        <svg viewBox="0 0 100 100">
          <polygon
            v-for="r in [9.5, 19, 28.5, 38]"
            :key="r"
            class="f-grid"
            :points="ring(r)"
          />
          <polygon
            v-for="(s, k) in data.series"
            :key="k"
            class="f-web"
            :class="`stroke-${k}`"
            :points="web(s)"
          />
          <text
            v-for="(_, i) in data.names"
            :key="i"
            :x="spoke(i, 45).split(',')[0]"
            :y="spoke(i, 45).split(',')[1]"
          >
            {{ i + 1 }}
          </text>
        </svg>
      </div>
      <ul class="f-facts">
        <li v-for="(name, i) in data.names" :key="i">
          <span class="f-nth">{{ i + 1 }}</span>
          <span class="f-name">{{ name }}</span>
          <b>{{ data.series.map((s) => s.said[i]).join(" · ") }}</b>
        </li>
      </ul>
    </div>

    <div v-else class="f-stack" aria-hidden="true">
      <template v-for="(name, i) in data.names" :key="i">
        <span class="f-slab" :style="slab(i)" />
        <div class="f-beside">
          <span class="f-name">{{ name }}</span
          ><b>{{ one.said[i] }}</b>
        </div>
      </template>
    </div>
  </div>
</template>
