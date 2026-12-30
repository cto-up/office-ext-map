/** From the one we want to the one that is always taken. */
const SIZES = [24, 20, 16];
export const HEAD_LINE = 1.15;
/** The width of a letter in bold, for its size, spaces included. */
const LETTER = 0.52;

function linesFor(words: string[], letters: number) {
  let [lines, at] = [1, 0];
  for (const { length } of words) {
    if (length > letters) return Infinity;
    if (at && at + 1 + length > letters) [lines, at] = [lines + 1, length];
    else at += (at && 1) + length;
  }
  return lines;
}

/** The largest size at which a name has room, and the lines it may take. */
export function headSize(name: string, width: number, height: number) {
  const words = name.split(/\s+/);
  const room = (size: number) =>
    Math.max(1, Math.floor(height / (size * HEAD_LINE)));
  const size =
    SIZES.find(
      (s) => linesFor(words, Math.floor(width / (s * LETTER))) <= room(s),
    ) ?? SIZES.at(-1)!;
  return { size, lines: room(size) };
}
