import { describe, expect, it } from "vitest";
import { linkOf, plain } from "../page/src/pageText";

describe("the text of a page", () => {
  it("reads the letters that Markdown writes as entities, once", () => {
    expect(plain("a &amp; b &lt;i&gt; &#39;c&#39; &quot;")).toBe(
      "a & b <i> 'c' \"",
    );
    expect(plain("&amp;lt; &nope; &#0; &#9999999;")).toBe(
      "&lt; &nope; &#0; &#9999999;",
    );
  });

  it("follows a link to a page or to an address, and no other", () => {
    const id = "10000000-0000-4000-8000-00000000000A";
    expect(linkOf(`/kb/p/${id}`)).toEqual({ page: id.toLowerCase() });
    expect(linkOf("https://a.test/x")).toEqual({ url: "https://a.test/x" });
    expect(linkOf("mailto:a@b.test")).toEqual({ url: "mailto:a@b.test" });
    for (const other of [
      "javascript:alert(1)",
      "/kb/p/../x",
      "/boards/1",
      "#a",
      "data:text/html,x",
    ])
      expect(linkOf(other)).toBeNull();
  });
});
