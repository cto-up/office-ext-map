import type { Locator, Page } from "@playwright/test";

/** The part of a thing, from 0 to 1, that has a contrast of 3 or more with
 * what is just outside its corner. */
export async function seenOf(page: Page, thing: Locator) {
  const { x, y, width, height } = (await thing.boundingBox())!;
  const png = await page.screenshot({
    clip: { x: x - 3, y: y - 3, width: width + 6, height: height + 6 },
  });
  return page.evaluate(
    async ({ url, part }) => {
      const image = new Image();
      image.src = url;
      await image.decode();
      const c = Object.assign(document.createElement("canvas"), {
        width: image.width,
        height: image.height,
      }).getContext("2d")!;
      c.drawImage(image, 0, 0);
      const { data } = c.getImageData(0, 0, image.width, image.height);
      const light = (at: number) => {
        const [r, g, b] = [0, 1, 2].map((i) => {
          const v = data[at + i]! / 255;
          return v <= 0.04045 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4;
        });
        return 0.2126 * r! + 0.7152 * g! + 0.0722 * b! + 0.05;
      };
      const back = light(0);
      let seen = 0;
      for (let at = 0; at < data.length; at += 4) {
        const l = light(at);
        if (Math.max(l, back) / Math.min(l, back) >= 3) seen++;
      }
      return seen / (data.length / 4) / part;
    },
    {
      url: `data:image/png;base64,${png.toString("base64")}`,
      part: (width * height) / ((width + 6) * (height + 6)),
    },
  );
}
