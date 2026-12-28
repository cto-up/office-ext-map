/** Where the person is, in the page's address. */
export interface Place {
  /** The map; empty for the list of maps. */
  map: string;
  view: "map" | "outline" | "links";
  /** On the map, the thing selected; in Links, the page in the middle. */
  at: string;
}

export function placeOf(path: string): Place {
  const [map = "", second = "", third = ""] = path.split("/").filter(Boolean);
  if (second === "links") return { map, view: "links", at: third };
  if (second === "outline") return { map, view: "outline", at: "" };
  return { map, view: "map", at: second };
}

export const pathTo = ({ map, view, at }: Place): string =>
  [map, view === "map" ? "" : view, view === "outline" ? "" : at]
    .filter(Boolean)
    .join("/");

const ID = "([0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12})";
const LINK = new RegExp(
  `^(?:https?://[^/\\s]+)?/(kb/p|i)/${ID}(?:[/?#]\\S*)?$`,
  "i",
);
/** The page or card of a pasted address of Office. */
export function linkOf(
  text: string,
): { type: "page" | "card"; ref: string } | null {
  const m = LINK.exec(text.trim());
  return (
    m && { type: m[1] === "i" ? "card" : "page", ref: m[2]!.toLowerCase() }
  );
}
export const looksLikeLink = (text: string) =>
  /^https?:\/\/\S+$/i.test(text.trim());
export const addressOf = (type: "page" | "card", ref: string, office = "") =>
  `${office}/${type === "page" ? "kb/p" : "i"}/${ref}`;
/** The address of Office, which a frame knows only as the page above it. */
export const officeAddress = (): string =>
  location.ancestorOrigins?.[0] ??
  (document.referrer && new URL(document.referrer).origin);
