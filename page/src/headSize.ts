/** From the one we want to the one that is always taken. */
const SIZES = [36, 30, 24, 20, 16];
export const HEAD_LINE = 1.15;
/** The width of a letter in bold, for its size, spaces included. */
const LETTER = 0.48;

function linesFor(words: string[], letters: number) {
  let [lines, at] = [1, 0];
  for (const { length } of words) {
    if (length > letters) return Infinity;
    if (at && at + 1 + length > letters) [lines, at] = [lines + 1, length];
    else at += (at && 1) + length;
  }
  return lines;
}

/** The largest size at which a name has room, and the lines it may take. With
 * `oneLine`, one size less is taken when the name is then on one line. */
export function headSize(
  name: string,
  width: number,
  height: number,
  oneLine = false,
) {
  const words = name.split(/\s+/);
  const room = (size: number) =>
    Math.max(1, Math.floor(height / (size * HEAD_LINE)));
  const lines = (size: number) =>
    linesFor(words, Math.floor(width / (size * LETTER)));
  const last = SIZES.length - 1;
  let i = SIZES.findIndex(
    (s) => s * HEAD_LINE <= height && lines(s) <= room(s),
  );
  if (i < 0) i = last;
  if (oneLine && i < last && lines(SIZES[i]!) > 1 && lines(SIZES[i + 1]!) === 1)
    i++;
  const size = SIZES[i]!;
  return { size, lines: room(size) };
}
