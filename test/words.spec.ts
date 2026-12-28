import { expect, it } from "vitest";
import { wordsFor } from "../page/src/i18n";

/** A map of one person would only change the words that say who sees it. */
it("says the same things in English and in French, each in its language", () => {
  const all = (o: object, path = ""): string[] =>
    Object.entries(o).flatMap(([k, v]) =>
      typeof v === "object"
        ? all(v, `${path}${k}.`)
        : [`${path}${k}:${typeof v}`],
    );
  expect(all(wordsFor("fr-FR"))).toEqual(all(wordsFor("en-GB")));
  expect(wordsFor("de")).toBe(wordsFor("en"));
});
