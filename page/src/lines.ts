/** Where a text that has too much is cut: under a whole line of it, so that
 * no line is seen by half. In its own pixels, whatever the zoom. */
export function wholeLines(el: HTMLElement, room: number): number {
  const box = el.getBoundingClientRect();
  const k = box.width / el.offsetWidth || 1;
  const lines: { top: number; end: number }[] = [];
  const texts = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
  const range = document.createRange();
  while (texts.nextNode()) {
    range.selectNodeContents(texts.currentNode);
    for (const r of range.getClientRects())
      if (r.width)
        lines.push({
          top: (r.top - box.top) / k,
          end: (r.bottom - box.top) / k,
        });
    if ((lines.at(-1)?.top ?? 0) > room) break;
  }
  const ends = lines.map((l) => l.end).filter((end) => end <= room);
  const whole = (end: number) =>
    !lines.some((l) => l.top < end - 1 && l.end > end + 1);
  return Math.max(0, ...ends.filter(whole)) || room;
}
