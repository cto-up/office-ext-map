import type { FrameLocator } from "@playwright/test";

export const slideOf = (f: FrameLocator) => f.locator(".sheet .slide");
/** What is wider than its place, or cut in the middle of a word. */
export const cut = (f: FrameLocator) =>
  slideOf(f).evaluate((slide) => {
    const out: string[] = [];
    const s = slide.getBoundingClientRect();
    if (slide.scrollWidth > slide.clientWidth + 1)
      out.push(
        ...[...slide.querySelectorAll("*")]
          .filter((e) => !e.closest(".sr, .f-rulers, .text-table *"))
          .filter((e) => e.getBoundingClientRect().right > s.right + 1)
          .map((e) => `<${e.tagName} class="${e.className}"> is outside`),
      );
    const walk = document.createTreeWalker(slide, NodeFilter.SHOW_TEXT);
    for (let t = walk.nextNode(); t; t = walk.nextNode()) {
      const el = t.parentElement!;
      if (el.closest(".sr, .f-rulers, .text-table") || !(t as Text).data.trim())
        continue;
      for (const m of (t as Text).data.matchAll(/[\p{L}\p{N}]+/gu)) {
        const r = document.createRange();
        r.setStart(t, m.index);
        r.setEnd(t, m.index + m[0].length);
        const boxes = r.getClientRects();
        const b = r.getBoundingClientRect();
        if (boxes.length > 1 && boxes[0]!.top !== boxes[1]!.top)
          out.push(`${m[0]} is in two`);
        if (b.left < s.left - 1 || b.right > s.right + 1)
          out.push(`${m[0]} is outside`);
      }
    }
    return out;
  });
