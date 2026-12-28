/** Writing Markdown in a field: what the row of formats and the keys do. */
import { formatText, type TextFormat } from "office-ext-sdk/text";

export const FORMATS: TextFormat[] = ["bold", "list", "boxes", "table", "link"];
const KEYS: Record<string, TextFormat> = { b: "bold", k: "link" };

export function format(field: HTMLTextAreaElement, what: TextFormat) {
  const was = field.value;
  const { text, start, end } = formatText(
    { text: was, start: field.selectionStart, end: field.selectionEnd },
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
  field.focus();
  field.setSelectionRange(from, was.length - same);
  const words = text.slice(from, text.length - same);
  // As if typed: the browser's own Undo takes it back.
  document.execCommand(words ? "insertText" : "delete", false, words);
  if (field.value !== text) {
    field.value = text;
    field.dispatchEvent(new Event("input"));
  }
  field.setSelectionRange(start, end);
}
export function formatKeys(e: KeyboardEvent) {
  const what = KEYS[e.key.toLowerCase()];
  if (!what || !(e.metaKey || e.ctrlKey) || e.altKey || e.shiftKey) return;
  e.preventDefault();
  format(e.target as HTMLTextAreaElement, what);
}
