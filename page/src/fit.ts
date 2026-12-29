/** The smallest size of the words of a note once open, on a screen 1280
 * pixels wide. The largest is that of its layout. */
export const MIN_WORDS = 24;
/** Each one is a layout of the page. */
const MEASURES = 8;

/** The largest size, between min and max, at which it fits; min when none
 * does. */
export function fitSize(
  fits: (px: number) => boolean,
  min: number,
  max: number,
): number {
  if (fits(max)) return max;
  let [good, bad] = [min, max];
  for (let i = 1; i < MEASURES; i++) {
    const px = (good + bad) / 2;
    if (fits(px)) good = px;
    else bad = px;
  }
  return good;
}
