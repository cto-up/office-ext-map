/** Writing Markdown in a field: what the row of formats and the keys do. */
import type { OfficeText } from "office-ext-sdk/parts/text";
import { formatText, type TextFormat } from "office-ext-sdk/text";

export const FORMATS: TextFormat[] = ["bold", "list", "boxes", "table", "link"];
const KEYS: Record<string, TextFormat> = { b: "bold", k: "link" };

/** What the person writes in: a field of a dialog, or a note's. */
type Field = HTMLTextAreaElement | OfficeText;

export function format(field: Field, what: TextFormat) {
  const was = field.value;
  const at =
    "selection" in field
      ? field.selection
      : { from: field.selectionStart, to: field.selectionEnd };
  const { text, start, end } = formatText(
    { text: was, start: at.from, end: at.to },
    what,
  );
  let from = 0;
  while (from < was.length && was[from] === text[from]) from++;
  let same = 0;
  while (
    same < Math.min(was.length, text.length) - from &&
    was.at(-1 - same) === text.at(-1 - same)
  )
    same++;
  const to = was.length - same;
  const words = text.slice(from, text.length - same);
  field.focus();
  if ("selection" in field)
    return field.change({ from, to, insert: words }, { from: start, to: end });
  field.setSelectionRange(from, to);
  // As if typed: the browser's own Undo takes it back.
  document.execCommand(words ? "insertText" : "delete", false, words);
  if (field.value !== text) {
    field.value = text;
    field.dispatchEvent(new Event("input"));
  }
  field.setSelectionRange(start, end);
}
export function formatKeys(e: KeyboardEvent, field?: OfficeText) {
  const what = KEYS[e.key.toLowerCase()];
  if (!what || !(e.metaKey || e.ctrlKey) || e.altKey || e.shiftKey) return;
  e.preventDefault();
  e.stopPropagation();
  format(field ?? (e.target as HTMLTextAreaElement), what);
}
