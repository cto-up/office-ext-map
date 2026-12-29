<script setup lang="ts">
import { computed } from "vue";
import DropDown, { type Choice } from "./DropDown.vue";
import Icon, { type IconName } from "./Icon.vue";
import type { Words } from "./i18n";
import {
  groupsOf,
  inReadingOrder,
  isShown,
  type GroupEl,
  type Thing,
} from "./model";
import type { Facts } from "./useFacts";
import type { Maps } from "./useMaps";

/** The map in words: by group, each thing with its arrows. */
const props = defineProps<{
  map: string;
  maps: Maps;
  facts: Facts;
  canEdit: boolean;
  w: Words;
  locale: string;
}>();
const emit = defineEmits<{
  open: [thing: Thing];
  show: [id: string];
  edit: [thing: Thing];
  connect: [thing: Thing];
  takeOff: [ids: string[]];
  own: [group: GroupEl];
  dropArrow: [id: string];
}>();

const here = computed(() => props.maps.of(props.map));
const byId = computed(() => new Map(here.value.things.map((t) => [t.id, t])));
const parts = computed(() => {
  const inside = groupsOf(here.value.things);
  const groups = inReadingOrder(
    here.value.things.filter((t) => t.type === "group"),
  );
  const rest = inReadingOrder(
    here.value.things.filter((t) => t.type !== "group"),
  );
  return [
    ...groups.map((g) => ({
      group: g as Thing | null,
      name: props.facts.nameOf(g),
      things: rest.filter((t) => inside.get(t.id) === g.id),
    })),
    {
      group: null as Thing | null,
      name: groups.length ? props.w.noGroup : "",
      things: rest.filter((t) => !inside.has(t.id)),
    },
  ].filter((p) => p.group || p.things.length);
});
const arrowsOf = (id: string) =>
  here.value.arrows.flatMap((a) => {
    const to = a.from === id ? byId.value.get(a.to) : undefined;
    return to
      ? [{ id: a.id, label: a.label, title: props.facts.nameOf(to) }]
      : [];
  });
const locked = (t: Thing) => props.facts.shut(t);
const day = (on: string) =>
  new Intl.DateTimeFormat(props.locale, {
    month: "long",
    day: "numeric",
    timeZone: "UTC",
  }).format(new Date(`${on}T00:00:00Z`));
function under(t: Thing) {
  if (t.type === "page") return props.facts.pageOf(t.ref)?.notebook ?? "";
  if (t.type === "submap") return locked(t) ? "" : props.maps.holds(t.ref);
  if (t.type !== "card") return "";
  const c = props.facts.cardOf(t.ref);
  return c
    ? [props.facts.columnOf(c), c.dueOn && day(c.dueOn)]
        .filter(Boolean)
        .join(", ")
    : "";
}
const icon = (t: Thing): IconName =>
  locked(t) ? "lock" : ("icon" in t && t.icon) || t.type;

function choices(t: Thing): Choice[] {
  return [
    { id: "show", label: props.w.showOnMap },
    ...(props.canEdit
      ? [
          ...(isShown(t) ? [] : [{ id: "edit", label: props.w.write }]),
          { id: "connect", label: props.w.connect },
          ...arrowsOf(t.id).map((a) => ({
            id: `a:${a.id}`,
            label: props.w.removeArrow(a.title),
          })),
          ...(t.type === "group"
            ? [{ id: "own", label: props.w.own, hint: props.w.ownHint }]
            : []),
          {
            id: "off",
            label: isShown(t) ? props.w.takeOff : props.w.delete,
            hint: isShown(t) ? props.w.stays[t.type] : undefined,
          },
        ]
      : []),
  ];
}
function pick(t: Thing, id: string) {
  if (id === "show") emit("show", t.id);
  else if (id === "edit") emit("edit", t);
  else if (id === "connect") emit("connect", t);
  else if (id === "own" && t.type === "group") emit("own", t);
  else if (id === "off") emit("takeOff", [t.id]);
  else emit("dropArrow", id.slice(2));
}
function main(t: Thing) {
  if (locked(t)) return;
  if (isShown(t)) emit("open", t);
  else if (props.canEdit) emit("edit", t);
  else emit("show", t.id);
}
</script>

<template>
  <div class="rows">
    <slot v-if="!parts.length" name="empty" />
    <section v-for="p in parts" :key="p.group?.id ?? ''">
      <header v-if="p.name">
        <h2 dir="auto">
          <Icon
            v-if="p.group && icon(p.group) !== 'group'"
            :name="icon(p.group)"
          />
          {{ p.name }}
        </h2>
        <DropDown
          v-if="p.group"
          class="square"
          end
          :label="`${w.more}: ${p.name}`"
          :choices="choices(p.group)"
          @pick="pick(p.group!, $event)"
        />
      </header>
      <ul>
        <li v-for="t in p.things" :key="t.id">
          <button
            type="button"
            class="row"
            :disabled="locked(t)"
            @click="main(t)"
          >
            <Icon :name="icon(t)" />
            <span class="grow">
              <span class="said" dir="auto">{{ facts.nameOf(t) }}</span>
              <span v-if="under(t)" class="muted small" dir="auto">{{
                under(t)
              }}</span>
              <span
                v-for="a in arrowsOf(t.id)"
                :key="a.id"
                class="muted small"
                dir="auto"
                >{{ w.to(a.label, a.title) }}</span
              >
            </span>
          </button>
          <DropDown
            class="square"
            end
            :label="`${w.more}: ${facts.nameOf(t)}`"
            :choices="choices(t)"
            @pick="pick(t, $event)"
          />
        </li>
      </ul>
    </section>
  </div>
</template>
