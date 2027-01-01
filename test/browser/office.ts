/** A page that stands for Office: the maps, the pages and the cards of one team
 * in memory, and a frame for each person, sandboxed as Office's own. */
import type { FrameLocator, Page } from "@playwright/test";
import type { AppCard, AppElement, AppOp } from "office-ext-sdk";
import type { OfficeText } from "office-ext-sdk/parts/text";
import { APP_SANDBOX, appSrcdoc } from "office-ext-sdk/frame";
import { readFileSync } from "node:fs";
import extension from "../../extension.json" with { type: "json" };

/** What each call needs, as Office refuses it. */
const NEEDS: Record<string, string> = {
  presence: "presence",
  editing: "presence",
  board: "cards:read",
  openCard: "cards:read",
  findPages: "pages:read",
  findPagesByTitle: "pages:read",
  pages: "pages:read",
  pageLinks: "pages:read",
  pageGraph: "pages:read",
  openPage: "pages:read",
  addImage: "state",
  images: "state",
  pageText: "pages:text",
};

export interface Doc {
  id: string;
  title: string;
  notebook: string;
  excerpt: string;
  /** Its whole text; its first lines, left out. */
  markdown?: string;
  /** Its text is refused. */
  unreadable?: boolean;
  /** The ids it links to. */
  to: string[];
  hidden?: boolean;
}
/** What Office keeps of an image; "gone" once it deleted it. */
export type Kept = { type: string; base64: string } | "gone";
export interface Person {
  id: string;
  locale?: string;
  path?: string;
  /** The card whose button opened the page. */
  card?: { id: string; title: string };
}
declare global {
  interface Window {
    office: {
      elements: Record<string, AppElement>;
      docs: Doc[];
      images: Record<string, Kept>;
      /** Set, an image waits for it before it is kept. */
      hold?: Promise<void>;
      calls: { who: string; method: string; params: any }[];
      paths: Record<string, string>;
      refresh: () => void;
      apply: (ops: AppOp[], from: string) => number;
      goTo: (who: string, path: string, card?: Person["card"]) => void;
    };
  }
}
export const uuid = (n: number) =>
  `10000000-0000-4000-8000-${String(n).padStart(12, "0")}`;

/** What is in the note or the name that a person writes. */
export const written = (f: FrameLocator) =>
  f.locator("office-text").evaluate((el) => (el as OfficeText).value);

/** Writes over all that is there, by the keyboard: Playwright's own fill does
 * not reach it in WebKit. */
export async function rewrite(page: Page, f: FrameLocator, text: string) {
  await f.locator("office-text").getByRole("textbox").focus();
  await page.keyboard.press("ControlOrMeta+a");
  await page.keyboard.insertText(text);
}

const LIGHT = {
  background: "40 17% 94%",
  foreground: "215 18% 13%",
  card: "60 20% 98%",
  "card-foreground": "215 18% 13%",
  popover: "60 20% 98%",
  "popover-foreground": "215 18% 13%",
  primary: "218 39% 19%",
  "primary-foreground": "60 20% 98%",
  muted: "40 13% 91%",
  "muted-foreground": "212 8% 36%",
  accent: "40 13% 91%",
  "accent-foreground": "215 18% 13%",
  border: "42 13% 85%",
  input: "216 6% 52%",
  ring: "214 42% 42%",
  link: "214 42% 42%",
};
const DARK = {
  ...LIGHT,
  background: "218 22% 9%",
  foreground: "40 17% 94%",
  card: "218 20% 12%",
  "card-foreground": "40 17% 94%",
  popover: "218 20% 14%",
  "popover-foreground": "40 17% 94%",
  primary: "40 17% 94%",
  "primary-foreground": "218 39% 12%",
  muted: "218 16% 18%",
  "muted-foreground": "216 10% 68%",
  accent: "218 16% 20%",
  "accent-foreground": "40 17% 94%",
  border: "218 14% 24%",
  input: "218 10% 46%",
  ring: "213 55% 66%",
  link: "213 55% 66%",
};

export async function openOffice(
  page: Page,
  people: Person[],
  {
    dark = false,
    canEdit = true,
    elements = {} as Record<string, AppElement>,
    docs = [] as Doc[],
    cards = [] as Partial<AppCard>[],
    truncated = false,
    images = {} as Record<string, Kept>,
  } = {},
) {
  const bundle = appSrcdoc(
    readFileSync(
      new URL("../../apps/ctoup_map_canvas/index.html", import.meta.url),
      "utf8",
    ),
  );
  const size = page.viewportSize()!;
  await page.setContent(
    `<!doctype html><title>Office</title><body style="margin:0">${people
      .map(
        (p) =>
          `<iframe id="${p.id}" title="${p.id}" sandbox="${APP_SANDBOX}" allow="fullscreen" style="display:block;border:0;width:${size.width}px;height:${size.height / people.length}px"></iframe>`,
      )
      .join("")}`,
  );
  await page.evaluate(
    ({
      people,
      bundle,
      theme,
      elements,
      docs,
      cards,
      truncated,
      canEdit,
      needs,
      permissions,
      images,
    }) => {
      const frame = (id: string) =>
        document.getElementById(id) as HTMLIFrameElement;
      const tell = (id: string, m: object) =>
        frame(id).contentWindow!.postMessage({ v: 1, ...m }, "*");
      const seen = (id: string) => {
        const d = docs.find((d) => d.id === id);
        if (!d || d.hidden) return { id, hidden: true as const };
        const { title, notebook, excerpt } = d;
        return {
          id,
          title,
          notebook,
          excerpt,
          updatedAt: "2026-12-28T00:00:00Z",
        };
      };
      const open = () => docs.filter((d) => !d.hidden);
      let version = 0;
      const changed: { version: number; op: AppOp }[] = [];
      /** The version that somebody's last change of a text made: the next goes
       * on from it, unless that one was refused. */
      const wrote = new Map<string, number>();
      /** As Office does: a text op becomes a patch with the whole text. */
      const patchOf = (op: AppOp): AppOp => {
        if (op.op !== "text") return op;
        const was = String(elements[op.id]?.[op.field] ?? "");
        let at = 0;
        let text = "";
        for (const part of op.changes as (number | [number, ...string[]])[]) {
          const [units, ...lines] = typeof part === "number" ? [part] : part;
          text +=
            typeof part === "number"
              ? was.slice(at, at + part)
              : lines.join("\n");
          at += units;
        }
        const { id, field, base, changes } = op;
        return { op: "patch", id, fields: { [field]: text }, base, changes };
      };
      const write = (who: string, op: AppOp & { op: "text" }) => {
        const key = `${who} ${op.id} ${op.field}`;
        const base = op.base ?? wrote.get(key) ?? -1;
        wrote.delete(key);
        const since = changed.some(
          (c) =>
            c.version > base &&
            c.op.id === op.id &&
            (c.op.op !== "patch" || op.field in c.op.fields),
        );
        if (base < 0 || since || !elements[op.id])
          throw { code: "text_moved", message: "It moved.", version };
        wrote.set(key, window.office.apply([op], who));
        return { version };
      };
      window.office = {
        elements,
        docs,
        images,
        calls: [],
        paths: {},
        refresh: () => people.forEach((p) => tell(p.id, { event: "refresh" })),
        goTo: (who, path, card) =>
          tell(who, { event: "navigate", data: { path, card } }),
        apply(given, from) {
          const ops = given.map(patchOf);
          version++;
          for (const op of ops)
            if (op.op === "put") elements[op.id] = op.element;
            else if (op.op === "del") delete elements[op.id];
            else if (op.op === "patch" && elements[op.id])
              elements[op.id] = { ...elements[op.id]!, ...op.fields } as any;
          for (const op of ops) changed.push({ version, op });
          for (const p of people)
            tell(p.id, {
              event: "ops",
              data: { version, ops, userId: from, clientId: from },
            });
          return version;
        },
      };
      const answer = (who: string, method: string, params: any): unknown => {
        window.office.calls.push({ who, method, params });
        if (needs[method] && !permissions.includes(needs[method]))
          throw { code: "permission_denied", message: needs[method] };
        switch (method) {
          case "connect": {
            const p = people.find((x) => x.id === who)!;
            return {
              elements: structuredClone(elements),
              version,
              canEdit,
              me: { userId: who, name: who, color: "#123456" },
              clientId: who,
              locale: p.locale ?? "en-GB",
              surface: "full_page",
              full: false,
              page: { path: p.path ?? "" },
              card: p.card,
              theme,
            };
          }
          case "apply":
            if (params.ops.length > 20)
              throw { code: "invalid_ops", message: "20 at most" };
            if (params.ops[0].op === "text") return write(who, params.ops[0]);
            return { version: window.office.apply(params.ops, who) };
          case "editing":
            for (const p of people)
              if (p.id !== who)
                tell(p.id, {
                  event: "editing",
                  data: {
                    userId: who,
                    name: who,
                    color: "#a05080",
                    connId: who,
                    element: params.element,
                    ...params.caret,
                  },
                });
            return true;
          case "presence":
            for (const p of people)
              if (p.id !== who)
                tell(p.id, {
                  event: "presence",
                  data: {
                    userId: who,
                    name: who,
                    color: "#a05080",
                    connId: who,
                    data: params,
                  },
                });
            return true;
          case "board":
            return {
              columns: [
                { id: "todo", name: "To do", kind: "TODO" },
                { id: "doing", name: "In progress", kind: "IN_PROGRESS" },
              ],
              cards,
              types: [],
              people: [],
              truncated: false,
            };
          case "findPages":
            return open()
              .filter((d) =>
                d.title.toLowerCase().includes(params.q.toLowerCase()),
              )
              .slice(0, 10)
              .map((d) => seen(d.id));
          case "findPagesByTitle":
            return params.titles.map((t: string) => {
              const same = open().filter(
                (d) => d.title.toLowerCase() === t.toLowerCase(),
              );
              return same.length === 1 ? seen(same[0]!.id) : null;
            });
          case "pages":
            return params.ids.map(seen);
          case "pageLinks": {
            const d = docs.find((d) => d.id === params.id);
            const from = open().filter((x) => x.to.includes(params.id));
            const to = (d?.to ?? []).map(seen).filter((x) => !("hidden" in x));
            return {
              from: from.slice(0, 100).map((x) => seen(x.id)),
              to: to.slice(0, 100),
              truncated: from.length > 100 || to.length > 100,
            };
          }
          case "pageText": {
            const d = docs.find((d) => d.id === params.id);
            if (!d || d.hidden || d.unreadable)
              throw { code: "not_found", message: "none" };
            const markdown = d.markdown ?? d.excerpt;
            return {
              id: d.id,
              title: d.title,
              markdown: markdown.slice(0, 100_000),
              truncated: markdown.length > 100_000,
            };
          }
          case "pageGraph": {
            const all = open();
            const at = new Map(all.map((d, i) => [d.id, i]));
            return {
              pages: all.map(({ id, title, notebook }) => ({
                id,
                title,
                notebook,
                own: true,
              })),
              links: all.flatMap((d, i) =>
                d.to.flatMap((t) => (at.has(t) ? [[i, at.get(t)!]] : [])),
              ),
              truncated,
            };
          }
          case "addImage": {
            if (!canEdit) throw { code: "app_read_only", message: "read" };
            const keep = async () => {
              await window.office.hold;
              const blob = new Blob([params.data], { type: params.type });
              const { width, height } = await createImageBitmap(blob).catch(
                () => {
                  throw {
                    code: "not_an_image",
                    message: "This file is not an image.",
                  };
                },
              );
              const id = `30000000-0000-4000-8000-${String(Object.keys(images).length).padStart(12, "0")}`;
              let text = "";
              for (const b of new Uint8Array(params.data))
                text += String.fromCharCode(b);
              images[id] = { type: params.type, base64: btoa(text) };
              return { id, width, height };
            };
            return keep();
          }
          case "images":
            if (params.ids.length > 20)
              throw { code: "invalid", message: "20 at most" };
            return params.ids.map((id: string) => {
              const kept = images[id];
              if (!kept || kept === "gone") return { id, gone: true };
              const data = Uint8Array.from(atob(kept.base64), (c) =>
                c.charCodeAt(0),
              ).buffer;
              return { id, type: kept.type, data };
            });
          case "action": {
            const { name, args } = params;
            if (name !== "pages.create") return { downloaded: true };
            // The person writes a title in Office's own dialog.
            const id = `20000000-0000-4000-8000-${String(docs.length).padStart(12, "0")}`;
            const title = args.title || "Written in Office";
            docs.push({
              id,
              title,
              notebook: "Product notes",
              excerpt: "",
              to: [],
            });
            return {
              id,
              title,
              url: `/kb/p/${id}`,
              notebookId: "nb-1",
              parentId: "pg-1",
            };
          }
          case "navigate":
            window.office.paths[who] = params.path;
        }
        return true;
      };
      window.addEventListener("message", async (e) => {
        const who = people.find(
          (p) => frame(p.id).contentWindow === e.source,
        )?.id;
        if (!who) return;
        try {
          tell(who, {
            id: e.data.id,
            result: await answer(who, e.data.method, e.data.params),
          });
        } catch (error) {
          tell(who, { id: e.data.id, error });
        }
      });
      for (const p of people) frame(p.id).srcdoc = bundle;
    },
    {
      people,
      elements,
      docs,
      cards: cards.map((c, i) => ({
        id: uuid(900 + i),
        title: "",
        ownerId: null,
        ownerName: null,
        status: "TODO",
        columnId: "todo",
        dueOn: null,
        tags: [],
        type: null,
        fields: {},
        version: 1,
        doneAt: null,
        waitsOn: [],
        neededBy: [],
        ...c,
      })),
      truncated,
      canEdit,
      images,
      needs: NEEDS,
      permissions: extension.apps[0]!.permissions,
      bundle,
      theme: {
        dark,
        vars: {
          ...(dark ? DARK : LIGHT),
          secondary: LIGHT.muted,
          "secondary-foreground": LIGHT.foreground,
          destructive: "0 70% 45%",
        },
        tokens: {
          error: dark ? "14 85% 66%" : "14 75% 38%",
          radius: "0.5rem",
          spacing: "0.25rem",
        },
      },
    },
  );
  return Object.fromEntries(
    people.map((p) => [
      p.id,
      page.frameLocator(`#${p.id}`).frameLocator("iframe"),
    ]),
  );
}

/** The frame Map runs in, once it is there. */
export async function inner(page: Page) {
  const at = page.frameLocator("iframe").first().locator("iframe");
  return (await (await at.elementHandle())!.contentFrame())!;
}
