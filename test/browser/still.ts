import { expect, type FrameLocator } from "@playwright/test";

/** Until nothing moves any more. */
export const still = (f: FrameLocator) =>
  expect
    .poll(async () => {
      const at = () =>
        f
          .locator(".layer")
          .evaluate(
            (l) =>
              l.getAttribute("style")! +
              [...l.querySelectorAll(".thing, .sheet")]
                .map((x) => x.getAttribute("style"))
                .join(),
          );
      const before = await at();
      await f
        .locator(".layer")
        .evaluate(
          () =>
            new Promise((r) =>
              requestAnimationFrame(() => requestAnimationFrame(r)),
            ),
        );
      return before === (await at());
    })
    .toBe(true);
