<script setup lang="ts">
import { lexer, type Token, type Tokens } from "marked";
import { computed, h, type VNodeChild } from "vue";
import type { Words } from "./i18n";
import { linkOf, plain, SHOWN_IN_OFFICE } from "./pageText";

/** The text of a page. It is somebody's Markdown: elements are made of it, and
 * never HTML. */
const props = defineProps<{ markdown: string; w: Words }>();
const emit = defineEmits<{ page: [id: string]; link: [url: string] }>();

const all = (tokens: Token[] | undefined): VNodeChild[] =>
  (tokens ?? []).map(one);
const inOffice = (what: string) =>
  h("span", { class: "in-office" }, `${what} · ${props.w.inOffice}`);

function link(t: Tokens.Link): VNodeChild {
  const to = linkOf(t.href);
  if (!to) return h("span", all(t.tokens));
  const go = (e: Event) => {
    e.preventDefault();
    e.stopPropagation();
    if ("page" in to) emit("page", to.page);
    else emit("link", to.url);
  };
  return h(
    "a",
    {
      role: "link",
      tabindex: 0,
      title: "url" in to ? to.url : undefined,
      onClick: go,
      onKeydown: (e: KeyboardEvent) => e.key === "Enter" && go(e),
    },
    all(t.tokens),
  );
}
const cells = (row: Tokens.TableCell[], tag: "th" | "td") =>
  h(
    "tr",
    row.map((c) =>
      h(tag, { style: { textAlign: c.align ?? undefined } }, all(c.tokens)),
    ),
  );
function item(i: Tokens.ListItem): VNodeChild {
  if (!i.task) return h("li", { dir: "auto" }, all(i.tokens));
  return h("li", { class: "task", dir: "auto" }, [
    h("input", {
      type: "checkbox",
      disabled: true,
      checked: i.checked,
      "aria-label": props.w.done,
    }),
    h("div", all(i.tokens)),
  ]);
}

function one(token: Token): VNodeChild {
  const t = token as Tokens.Generic;
  switch (t.type) {
    case "space":
    case "def":
    case "checkbox":
      return null;
    case "heading":
      return h(
        `h${Math.min(6, 3 + t.depth - top.value)}`,
        { dir: "auto" },
        all(t.tokens),
      );
    case "paragraph":
      return h("p", { dir: "auto" }, all(t.tokens));
    case "text":
      return t.tokens ? all(t.tokens) : plain(t.text);
    case "escape":
      return t.text;
    case "strong":
    case "em":
    case "del":
      return h(t.type, all(t.tokens));
    case "codespan":
      return h("code", t.text);
    case "code":
      return SHOWN_IN_OFFICE.has(t.lang ?? "")
        ? h("p", inOffice(props.w.live))
        : h("pre", { dir: "ltr" }, h("code", t.text));
    case "blockquote":
      return h("blockquote", all(t.tokens));
    case "list":
      return h(
        t.ordered ? "ol" : "ul",
        { start: t.ordered && t.start !== 1 ? t.start : undefined },
        (t as Tokens.List).items.map(item),
      );
    case "table": {
      const { header, rows } = t as Tokens.Table;
      return h("div", { class: "table" }, [
        h("table", [
          h("thead", cells(header, "th")),
          h(
            "tbody",
            rows.map((r) => cells(r, "td")),
          ),
        ]),
      ]);
    }
    case "hr":
    case "br":
      return h(t.type);
    case "image":
      return inOffice(plain(t.text) || props.w.picture);
    case "link":
      return link(t as Tokens.Link);
    default:
      return /^<br\s*\/?>\s*$/i.test(t.raw) ? h("br") : t.raw;
  }
}

const tokens = computed(() => lexer(props.markdown));
/** Its largest heading comes under the title, whatever its level. */
const top = computed(() =>
  Math.min(
    6,
    ...tokens.value.flatMap((t) => (t.type === "heading" ? [t.depth] : [])),
  ),
);
const Text = () => all(tokens.value);
</script>

<template>
  <div class="page-text"><Text /></div>
</template>
