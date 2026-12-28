import type { AppElement } from "office-ext-sdk";
import { uuid, type Doc } from "./office";

const doc = (
  n: number,
  title: string,
  notebook: string,
  excerpt: string,
  to: number[],
  more = {},
): Doc => ({
  id: uuid(n),
  title,
  notebook,
  excerpt,
  to: to.map(uuid),
  ...more,
});
export const docs = (): Doc[] => [
  doc(
    1,
    "Interview notes: Acme",
    "Research",
    "They would commit for a year if they could leave after three months.",
    [],
  ),
  doc(
    2,
    "Why customers leave",
    "Research",
    "Price is the second reason. The first is a slow start.",
    [1],
  ),
  doc(
    3,
    "Decision: three plans",
    "Decisions",
    "Starter, Team and Company. Yearly is offered on all three.",
    [1, 6],
  ),
  doc(
    4,
    "Billing rules today",
    "Finance",
    "One price per seat, monthly, with no notice.",
    [],
  ),
  doc(5, "Secret pay of the board", "HR", "Nobody should read this.", [3], {
    hidden: true,
  }),
  doc(6, "Price list 2026", "Finance", "All prices.", []),
  doc(7, "Roadmap, first quarter", "Planning", "What comes.", [3]),
  doc(8, "Alone in its notebook", "People", "Nothing links here.", []),
];
export const cards = () => [
  {
    id: uuid(901),
    title: "Write the pricing page",
    columnId: "doing",
    status: "IN_PROGRESS",
    dueOn: "2027-01-12",
    ownerId: "u",
    ownerName: "Ines Cole",
  },
  {
    id: uuid(902),
    title: "Check the terms with Legal",
    dueOn: "2027-01-08",
    ownerId: "v",
    ownerName: "Tom Hart",
  },
];
const ref = (type: string, n: number, x: number, y: number): AppElement => ({
  type,
  map: "m1",
  ref: uuid(n),
  x,
  y,
  w: 240,
});
const arrow = (from: string, to: string, label = ""): AppElement => ({
  type: "arrow",
  map: "m1",
  from,
  to,
  label,
});
/** The map of the design. */
export const elements = (): Record<string, AppElement> => ({
  m1: { type: "map", name: "Pricing relaunch", order: 1 },
  m2: { type: "map", name: "Onboarding", order: 2 },
  g1: {
    type: "group",
    map: "m1",
    x: 0,
    y: 0,
    w: 576,
    h: 436,
    title: "What customers say",
  },
  g2: {
    type: "group",
    map: "m1",
    x: 712,
    y: 0,
    w: 620,
    h: 436,
    title: "What we decided",
  },
  acme: ref("page", 1, 24, 56),
  leave: ref("page", 2, 24, 254),
  shut: ref("page", 5, 312, 254),
  plans: ref("page", 3, 736, 152),
  bill: ref("page", 4, 312, 510),
  write: ref("card", 901, 1060, 56),
  legal: ref("card", 902, 1060, 270),
  n1: {
    type: "note",
    map: "m1",
    x: 312,
    y: 56,
    w: 232,
    h: 148,
    text: "A yearly price comes up in most calls. Is it the price, or the commitment?",
    color: "yellow",
  },
  n2: {
    type: "note",
    map: "m1",
    x: 736,
    y: 524,
    w: 248,
    h: 120,
    text: "Open question: what happens to today's customers?",
    color: "yellow",
  },
  a1: arrow("acme", "n1"),
  a2: arrow("n1", "plans", "led to"),
  a3: arrow("plans", "write"),
  a4: arrow("plans", "legal"),
  a5: arrow("plans", "n2", "leaves open"),
  a6: arrow("bill", "n2", "explains"),
});
