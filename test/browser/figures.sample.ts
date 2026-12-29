import { deflateSync } from "node:zlib";

/** A note for each layout that draws a figure. */
export const SAMPLES = {
  bars: "# Why customers leave\n\n| Reason | Share |\n|---|---|\n| Slow start | 48% |\n| Price | 25% |\n| No answer | 17% |\n| Other | 10% |",
  lines:
    "# Yearly plans took off\n\n| Month | Yearly | Monthly |\n|---|---|---|\n| January | 12 | 40 |\n| February | 19 | 38 |\n| March | 31 | 35 |\n| April | 44 | 30 |\n| May | 58 | 27 |\n| June | 71 | 22 |",
  area: "# Income by plan\n\n| Quarter | Company | Team | Starter |\n|---|---|---|---|\n| Q1 | 1.2 M€ | 0.8 M€ | 0.5 M€ |\n| Q2 | 1.6 M€ | 1.1 M€ | 0.5 M€ |\n| Q3 | 2.1 M€ | 1.3 M€ | 0.6 M€ |\n| Q4 | 2.9 M€ | 1.4 M€ | 0.6 M€ |",
  donut:
    "# Where the time goes\n\n| Task | Hours |\n|---|---|\n| Looking for a file | 6 h |\n| Meetings | 12 h |\n| Writing | 9 h |\n| The rest | 8 h |",
  funnel:
    "# One visitor in forty stays\n\n| Step | People |\n|---|---|\n| Visit | 12,000 |\n| Trial | 3,100 |\n| First project | 1,150 |\n| Subscription | 300 |",
  gauge: "68%\n\nof the teams come back every week",
  radar:
    "# Us and them\n\n| What counts | Us | Them |\n|---|---|---|\n| Price | 4 | 3 |\n| Speed | 5 | 2 |\n| Support | 4 | 4 |\n| Privacy | 5 | 1 |\n| Integrations | 2 | 5 |",
  stats:
    "# One month with one team\n\n- 25 %: of the time went to looking for a file\n- 48 %: fewer meetings\n- 5 min: for the report, not 6 h",
  timeline:
    "# In six months, everybody\n\n- January: one team, on a real project\n- March: three teams, and their guests\n- May: the old tools are read only\n- June: everybody",
  matrix:
    "# What to do first\n\nEffort / Value\n\n- Do now: the search, the templates\n- Plan: the mobile app\n- If there is time: the colours\n- Leave: the old reports",
  steps:
    "# Start small\n\n1. One team: the one that asks\n2. One month: a real project, not a test\n3. Everybody: once the first team says so",
  cycle:
    "# Every week\n\n- Plan: Monday, half an hour\n- Do: one thing at a time\n- Show: Thursday, to a customer\n- Learn: write what surprised us",
  pyramid:
    "# What makes a team work\n\n- Results\n- Commitment: we decide, then we do\n- Debate: we disagree out loud\n- Trust: nobody hides a mistake",
  iceberg:
    "# What a price hides\n\n- The licence: 12 € a month\n- The training: two days a person\n- The migration\n- The habits to change",
  tree: "# Who does what\n\n- Office\n  - Product\n    - Design\n    - Research\n  - Customers\n    - Support\n    - Sales\n  - Operations",
  flow: "# From a request to a release\n\n- Request -> Review -> Build -> Release\n- Review -> Request: to correct\n- Build -> Tests\n- Tests -> Release: all pass",
  before:
    "6 h -> 5 min\n\n## Before\nThe report is copied by hand from four tools.\n\n## After\nIt is there on Monday morning, with its sources.",
  ledger:
    "## Gains\n- One place to look\n- Half the meetings\n- New people start in a day\n\n## Costs\n- Two days to move the files\n- One habit to change",
  decision:
    "# When a customer calls\n\n- The invoice is wrong: correct it at once, then say why\n- The tool is down: send the status page\n- They want to leave: listen, and call back the same day",
  table:
    "# Three plans\n\n| Plan | Starter | Team | Company |\n|---|---|---|---|\n| Teams | 1 | 5 | All |\n| Price | 0 € | 12 € | On demand |\n| Yearly | No | Yes | Yes |\n| Support | Forum | A day | An hour |",
  people:
    "# Who you will work with\n\n- Lea Martin: project lead\n- Jean-Luc Moreau: migration\n- Ana de la Cruz: training\n- Émile: support",
  dialogue:
    "# On the phone\n\nCustomer: We have a tool already.\nYou: What does it do on a Monday morning?\nCustomer: Nothing. We open five of them.\nYou: Then let us look at Monday.",
  callout:
    "## Nothing is deleted before March\n\nExport your files before the 28th: after that day, ask Support.",
  term: "Churn\n\nThe share of customers who leave in a month.\n\n*Ours is 3%, and was 7% a year ago.*",
  cover:
    "# A town where every team has its house\n\nThe tour, in twenty minutes",
  gallery:
    "# Four rooms, one town\n\n- Office: where the day starts\n- Hub: the agents\n- Practice: a talk before the real one\n- Care: who needs a hand",
  logos:
    "# They work in it already\n\n- Acme\n- Northwind\n- Initech\n- Umbrella",
  points:
    "# The new home page\n\n- 18,20: The menu, always there\n- 62,35: Your day, in one look\n- 70,80: What waits for you",
} as const;
export type Sample = keyof typeof SAMPLES;
export const PICTURED = ["cover", "points", "gallery", "logos"];

/** A picture of one colour, or of bands of several. */
export function picture(w: number, h: number, ...colors: number[][]): string {
  const table = Array.from({ length: 256 }, (_, n) => {
    for (let k = 0; k < 8; k++) n = n & 1 ? 0xedb88320 ^ (n >>> 1) : n >>> 1;
    return n >>> 0;
  });
  const chunk = (type: string, data: Buffer) => {
    const body = Buffer.concat([Buffer.from(type), data]);
    let c = 0xffffffff;
    for (const b of body) c = table[(c ^ b) & 255]! ^ (c >>> 8);
    const [len, crc] = [Buffer.alloc(4), Buffer.alloc(4)];
    len.writeUInt32BE(data.length);
    crc.writeUInt32BE((c ^ 0xffffffff) >>> 0);
    return Buffer.concat([len, body, crc]);
  };
  const head = Buffer.alloc(13);
  head.writeUInt32BE(w);
  head.writeUInt32BE(h, 4);
  head.set([8, 2, 0, 0, 0], 8);
  const rows = Array.from({ length: h }, (_, y) => {
    const color = colors[Math.floor((y / h) * colors.length)]!;
    return Buffer.from([0, ...Array.from({ length: w }, () => color).flat()]);
  });
  return Buffer.concat([
    Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]),
    chunk("IHDR", head),
    chunk("IDAT", deflateSync(Buffer.concat(rows))),
    chunk("IEND", Buffer.alloc(0)),
  ]).toString("base64");
}
