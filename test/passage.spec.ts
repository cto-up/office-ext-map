import { textHtml } from "office-ext-sdk/text";
import { afterEach, describe, expect, it } from "vitest";
import { passageOf } from "../page/src/passage";

const draw = (markdown: string) => {
  const root = document.createElement("div");
  root.innerHTML = textHtml(markdown, { largest: 3, boxes: "read" });
  document.body.append(root);
  return root;
};
/** From the first of these words to the end of the last ones. */
function choose(root: Element, from: string, to = from): Range {
  const range = document.createRange();
  const texts = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
  let begun = false;
  while (texts.nextNode()) {
    const node = texts.currentNode as Text;
    const a = node.data.indexOf(from);
    if (!begun && a >= 0) {
      range.setStart(node, a);
      begun = true;
    }
    const b = node.data.indexOf(to, from === to ? Math.max(0, a) : 0);
    if (begun && b >= 0) {
      range.setEnd(node, b + to.length);
      return range;
    }
  }
  throw new Error(`"${from}" to "${to}" is not there`);
}
const whole = (markdown: string) => {
  const root = draw(markdown);
  const range = document.createRange();
  range.selectNodeContents(root);
  return passageOf(root, range);
};
afterEach(() => document.body.replaceChildren());

describe("a passage of a page", () => {
  it.each([
    "We sell **three plans**, and *nothing else*, from ~~May~~ January.",
    "## Why\n\nTwo lines\nin one paragraph.\n\n### Then\n\n---\n\nThe end.",
    "- One\n- Two\n  - Under two\n- [Three](/kb/p/3)",
    "3. Third\n4. Fourth",
    "- [x] Ask Finance\n- [ ] Ask Legal",
    "| Plan | Price |\n| --- | ---: |\n| Starter | 9 |\n| A \\| B | **19** |",
    '```js\nconst a = "<b>";\n\nb();\n```',
    "> Said once\n>\n> and again",
    "See https://example.com/a_b and [ours](https://example.com/c).",
    "Press `a|b` or ``a`b``.".replace("``a`b``", "`` a`b ``"),
  ])("is the same Markdown when it is all taken: %s", (markdown) => {
    expect(whole(markdown)).toBe(markdown);
  });

  it("keeps the signs that somebody typed as words", () => {
    for (const typed of [
      "2 \\* 3 \\* 4 and \\_so\\_ on, snake_case",
      "1\\. not a list",
      "\\# not a heading",
      "\\[not\\](a link) &amp;lt;",
      "<b>not bold</b>",
    ]) {
      const again = whole(typed);
      expect(draw(again).textContent).toBe(draw(typed).textContent);
      expect(draw(again).querySelector("em, ol, h3, a, b")).toBeNull();
    }
  });

  it("is some words of a line, with how they look", () => {
    const root = draw(
      "- We sell **three plans** here\n- Two\n\n```\nlet a_b = 1;\n```",
    );
    expect(passageOf(root, choose(root, "sell"))).toBe("sell");
    expect(passageOf(root, choose(root, "plans"))).toBe("**plans**");
    expect(passageOf(root, choose(root, "plans", "here"))).toBe(
      "**plans** here",
    );
    expect(passageOf(root, choose(root, "here", "Two"))).toBe("- here\n- Two");
    expect(passageOf(root, choose(root, "a_b"))).toBe("a_b");
  });

  it("is whole rows of a table, under its head", () => {
    const root = draw(
      "| Plan | Price |\n| --- | ---: |\n| Starter | 9 |\n| Team | 19 |\n| Large | 29 |\n\nAfter",
    );
    expect(passageOf(root, choose(root, "Team"))).toBe("Team");
    expect(passageOf(root, choose(root, "19", "Large"))).toBe(
      "| Plan | Price |\n| --- | ---: |\n| Team | 19 |\n| Large | 29 |",
    );
    expect(passageOf(root, choose(root, "29", "After"))).toBe(
      "| Plan | Price |\n| --- | ---: |\n| Large | 29 |\n\nAfter",
    );
  });

  it("is nothing outside of the text, and only what is inside of it", () => {
    const root = draw("Inside");
    const out = document.createElement("p");
    out.textContent = "Outside";
    root.before(out);
    const range = document.createRange();
    range.selectNodeContents(out);
    expect(passageOf(root, range)).toBe("");
    range.setEnd(root.querySelector("p")!.firstChild!, 2);
    expect(passageOf(root, range)).toBe("In");
  });
});
