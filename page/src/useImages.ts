import type { OfficeApp } from "office-ext-sdk";
import { shallowRef } from "vue";

/** Those that Office takes. */
export const IMAGE_TYPES = [
  "image/png",
  "image/jpeg",
  "image/webp",
  "image/gif",
];
const MAX_IMAGES_ASKED = 20;
/** Until those that could not be read are asked for again. */
const AGAIN = 10_000;

/** The images of the notes, read once each when they come into view. */
export function useImages(app: OfficeApp) {
  /** Their addresses in this page; null for one that Office no longer has. */
  const urls = shallowRef(new Map<string, string | null>());
  const asked = new Set<string>();
  let over = false;

  async function read(ids: string[]) {
    try {
      const got = await app.images(ids);
      if (over) return;
      const next = new Map(urls.value);
      for (const g of got)
        next.set(
          g.id,
          "gone" in g
            ? null
            : URL.createObjectURL(new Blob([g.data], { type: g.type })),
        );
      urls.value = next;
    } catch {
      setTimeout(() => {
        for (const id of ids) asked.delete(id);
        if (!over) want(ids);
      }, AGAIN);
    }
  }
  function want(ids: string[]) {
    const fresh = [...new Set(ids)].filter((id) => !asked.has(id));
    for (const id of fresh) asked.add(id);
    for (let i = 0; i < fresh.length; i += MAX_IMAGES_ASKED)
      void read(fresh.slice(i, i + MAX_IMAGES_ASKED));
  }
  function stop() {
    over = true;
    for (const url of urls.value.values()) if (url) URL.revokeObjectURL(url);
  }
  return {
    want,
    /** Undefined while it is read. */
    urlOf: (id: string) => urls.value.get(id),
    stop,
  };
}
/** Null for one that is gone, undefined while it is read. */
export type UrlOf = (id: string) => string | null | undefined;
export type Images = ReturnType<typeof useImages>;
