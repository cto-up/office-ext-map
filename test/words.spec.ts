import { expect, it } from "vitest";
import { wordsFor } from "../page/src/i18n";
import { NOTE_ICONS, type Thing } from "../page/src/model";
import { NOTE_DRAWINGS } from "../page/src/noteIcons";
import { kindOf } from "../page/src/useFacts";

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

it("gives each icon a name of its own and a drawing", () => {
  for (const l of ["en", "fr"]) {
    const names = NOTE_ICONS.map((id) => wordsFor(l).icons[id].toLowerCase());
    expect(new Set(names).size).toBe(NOTE_ICONS.length);
  }
  expect(Object.keys(NOTE_DRAWINGS)).toEqual(NOTE_ICONS);
  for (const id of NOTE_ICONS)
    expect(NOTE_DRAWINGS[id].length).toBeGreaterThan(0);
});

it("names a note by its icon and its first words, in each language", () => {
  const risk = { type: "note", icon: "risk" } as Thing;
  expect(kindOf(risk, wordsFor("en"))).toBe("Note, risk");
  expect(kindOf(risk, wordsFor("fr"))).toBe("Note, risque");
  expect(kindOf({ type: "note", icon: "" } as Thing, wordsFor("en"))).toBe(
    "Note",
  );
});
