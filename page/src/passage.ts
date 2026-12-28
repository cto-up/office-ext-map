/** What is chosen in a text drawn by textHtml, back in Markdown. */

const BLOCK =
  "p, ul, ol, li, table, thead, tbody, tr, th, td, blockquote, pre, hr, h1, h2, h3, h4, h5, h6, div";
/** What is chosen one after the other with the keys. */
const PIECES = "p, li, tr, blockquote, pre, h1, h2, h3, h4, h5, h6";

const elementOf = (node: Node) =>
  (node.nodeType === Node.ELEMENT_NODE ? node : node.parentElement) as Element;

/** Words that Markdown would take for signs. */
const escaped = (text: string) =>
  text
    .replace(/\s+/g, " ")
    .replace(/\\(?=[!-/:-@[-`{-~])/g, "\\\\")
    .replace(/[*`]|~~|\[(?=[^\]]*\]\()|&(?=#?\w+;)/g, "\\$&")
    .replace(/(?<![\p{L}\p{N}])_|_(?![\p{L}\p{N}])/gu, "\\_");
const START = /^(?:(#{1,6}|[-+>])|(\d+)([.)]))(?=\s|$)/;
const asWords = (line: string) =>
  line.replace(START, (all, sign, number, dot) =>
    sign ? `\\${all}` : `${number}\\${dot}`,
  );

/** The signs go against the words: "**word **" is not bold. */
function marked(words: string, sign: string): string {
  const inside = words.trim();
  if (!inside) return words;
  const at = words.indexOf(inside);
  return (
    words.slice(0, at) + sign + inside + sign + words.slice(at + inside.length)
  );
}
function code(text: string): string {
  const longest = Math.max(
    0,
    ...(text.match(/`+/g) ?? []).map((t) => t.length),
  );
  const sign = "`".repeat(longest + 1);
  return longest ? `${sign} ${text} ${sign}` : text && sign + text + sign;
}
function link(el: Element): string {
  const words = within(el).trim();
  const to = el.getAttribute("href") ?? "";
  if (!to || el.textContent === to) return el.textContent ?? "";
  return words && `[${words}](${/[()\s]/.test(to) ? `<${to}>` : to})`;
}
function inline(node: Node): string {
  if (node.nodeType === Node.TEXT_NODE) return escaped(node.textContent ?? "");
  if (node.nodeType !== Node.ELEMENT_NODE) return within(node);
  const el = node as Element;
  if (el.matches("input, .text-instead")) return "";
  switch (el.localName) {
    case "br":
      return "\n";
    case "strong":
      return marked(within(el), "**");
    case "em":
      return marked(within(el), "*");
    case "s":
      return marked(within(el), "~~");
    case "code":
      return code(el.textContent ?? "");
    case "a":
      return link(el);
  }
  return within(el);
}
const within = (node: Node) => [...node.childNodes].map(inline).join("");
const lines = (words: string) =>
  words
    .split("\n")
    .map((line) => asWords(line.trim()))
    .join("\n")
    .trim();

const indent = (text: string, by: number) =>
  text.replace(/\n(?=[^\n])/g, `\n${" ".repeat(by)}`);

function list(el: Element): string {
  let n = Number(el.getAttribute("start") ?? 1);
  return [...el.children]
    .flatMap((entry) => {
      const lead = el.localName === "ol" ? `${n++}. ` : "- ";
      const box = entry.querySelector(
        ":scope > input, :scope > p:first-child > input",
      );
      const tick = box ? `[${box.hasAttribute("checked") ? "x" : " "}] ` : "";
      const loose = !!entry.querySelector(":scope > p + *");
      const text = blocks(entry).join(loose ? "\n\n" : "\n");
      return text ? lead + tick + indent(text, lead.length) : [];
    })
    .join("\n");
}

function table(el: Element): string {
  const rows = [...el.querySelectorAll("tr")];
  if (!rows.length) return "";
  const line = (cells: string[]) => `| ${cells.join(" | ")} |`;
  const [head, ...rest] = rows.map((row) =>
    line(
      [...row.children].map((cell) =>
        within(cell).replace(/\s+/g, " ").trim().replace(/\|/g, "\\|"),
      ),
    ),
  );
  const sides = [...rows[0]!.children].map((cell) => {
    const side = /text-align:\s*(\w+)/.exec(cell.getAttribute("style") ?? "");
    return { right: "---:", center: ":---:" }[side?.[1] ?? ""] ?? "---";
  });
  return [head, line(sides), ...rest].join("\n");
}

function block(el: Element): string {
  switch (el.localName) {
    case "ul":
    case "ol":
      return list(el);
    case "table":
      return table(el);
    case "blockquote":
      return blocks(el).join("\n\n").replace(/^/gm, "> ").replace(/ $/gm, "");
    case "hr":
      return "---";
    case "pre": {
      const text = (el.textContent ?? "").replace(/\n$/, "");
      const sign = /`{3}/.test(text) ? "~~~~" : "```";
      const language = /language-(\S+)/.exec(
        el.querySelector("code")?.className ?? "",
      );
      return text.trim() && `${sign}${language?.[1] ?? ""}\n${text}\n${sign}`;
    }
    case "p":
      return lines(within(el));
  }
  const level = /^h([1-6])$/.exec(el.localName);
  if (!level) return blocks(el).join("\n\n");
  const words = within(el).replace(/\s+/g, " ").trim();
  // Drawn one level lower, under the title of its page.
  return words && `${"#".repeat(Math.max(1, Number(level[1]) - 1))} ${words}`;
}
function blocks(node: Node): string[] {
  const out: string[] = [];
  let words = "";
  const said = () => {
    if (words.trim()) out.push(lines(words));
    words = "";
  };
  for (const child of node.childNodes) {
    const el = child as Element;
    if (child.nodeType === Node.ELEMENT_NODE && el.matches(BLOCK)) {
      said();
      const text = block(el);
      if (text) out.push(text);
    } else words += inline(child);
  }
  said();
  return out;
}

/** The part of a range that is in this text, or null. */
export function inText(root: Element, chosen: Range): Range | null {
  if (chosen.collapsed || !chosen.intersectsNode(root)) return null;
  const range = chosen.cloneRange();
  if (!root.contains(range.startContainer)) range.setStart(root, 0);
  if (!root.contains(range.endContainer))
    range.setEnd(root, root.childNodes.length);
  return range.collapsed ? null : range;
}

/** Some words of a line are those words; several cells are their whole rows,
 * under the head of their table. */
export function passageOf(root: Element, chosen: Range): string {
  const range = inText(root, chosen);
  if (!range) return "";
  const first = elementOf(range.startContainer).closest("tr");
  const last = elementOf(range.endContainer).closest("tr");
  const oneCell = elementOf(range.commonAncestorContainer).closest("td, th");
  if (first && !oneCell) range.setStartBefore(first);
  if (last && !oneCell) range.setEndAfter(last);
  const box = document.createElement("div");
  box.append(range.cloneContents());
  const whole = !!box.querySelector(BLOCK);
  for (
    let up = elementOf(range.commonAncestorContainer);
    up !== root;
    up = up.parentElement!
  ) {
    if (whole ? up.localName === "div" : up.matches(`${BLOCK}, pre code`))
      continue;
    const wrap = up.cloneNode() as Element;
    wrap.append(...box.childNodes);
    box.append(wrap);
  }
  const head = first?.closest("table")?.querySelector("thead");
  const part = box.querySelector("table");
  if (!oneCell && head && part && !part.querySelector("th"))
    part.prepend(head.cloneNode(true));
  return blocks(box).join("\n\n");
}

/** The pieces of a text that keys go through, none inside another. */
export const piecesOf = (root: Element): Element[] =>
  [...root.querySelectorAll(PIECES)].filter(
    (el) => !el.parentElement!.closest(PIECES) && el.textContent?.trim(),
  );
