import { expect, it } from "vitest";
import {
  addressOf,
  linkOf,
  looksLikeLink,
  pathTo,
  placeOf,
} from "../page/src/place";

const ID = "0f0e0d0c-1111-4222-8333-444455556666";

it.each([
  ["", { map: "", view: "map", at: "" }],
  ["m1", { map: "m1", view: "map", at: "" }],
  ["m1/p2", { map: "m1", view: "map", at: "p2" }],
  ["m1/links", { map: "m1", view: "links", at: "" }],
  [`m1/links/${ID}`, { map: "m1", view: "links", at: ID }],
  ["m1/outline", { map: "m1", view: "outline", at: "" }],
] as const)("goes from %j to a place and back", (path, place) => {
  expect(placeOf(path)).toEqual(place);
  expect(pathTo(place)).toBe(path);
});

it("knows the link of a page and of a card, and no other", () => {
  expect(linkOf(` https://acme.404ville.com/kb/p/${ID}?team=x `)).toEqual({
    type: "page",
    ref: ID,
  });
  expect(linkOf(`https://acme.404ville.com/i/${ID.toUpperCase()}`)).toEqual({
    type: "card",
    ref: ID,
  });
  for (const type of ["page", "card"] as const)
    expect(linkOf(addressOf(type, ID, "https://a.b"))).toEqual({
      type,
      ref: ID,
    });
  for (const no of [
    ID,
    "https://example.com/",
    `https://a.b/kb/${ID}`,
    `see /kb/p/${ID}`,
    `https://a.b/kb/p/${ID}x`,
  ])
    expect(linkOf(no)).toBeNull();
  expect(looksLikeLink("https://example.com/a")).toBe(true);
  expect(looksLikeLink("pricing https://example.com")).toBe(false);
});
