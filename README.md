# Map

An extension of Office: a team's notebook pages, cards and notes on one canvas, and how they connect. A page; no service, no database. How to use it: [docs/use-it.md](docs/use-it.md).

| File                                       | Holds                                                                                                                                           |
| ------------------------------------------ | ----------------------------------------------------------------------------------------------------------------------------------------------- |
| `extension.json`                           | What the extension is: its page, its permissions, and the elements of a map                                                                     |
| `page/src/model.ts`                        | What a map holds, where things are, how arrows go. Plain functions                                                                              |
| `page/src/useMaps.ts`                      | The maps, live, their limits, and how a change is sent                                                                                          |
| `page/src/useFacts.ts`                     | What Office says of pages and cards, read when looked at                                                                                        |
| `page/src/useImages.ts`                    | The images of notes, read when they come into view. Office keeps them; a note has the id                                                        |
| `page/src/graph.ts`                        | Where the pages go when drawn by their links                                                                                                    |
| `page/src/canvasFile.ts`                   | Maps as [JSON Canvas 1.0](https://jsoncanvas.org/spec/1.0/) files                                                                               |
| `page/src/noteIcons.ts`                    | The drawing of each icon, from [Lucide](https://lucide.dev) (ISC); their names by theme are in `model.ts`                                       |
| `page/src/story.ts`                        | The order of a story: along the arrows, or as it was kept                                                                                       |
| `page/src/Slide.vue`, `page/src/fit.ts`    | A note once open or presented, and the largest size at which its words fit                                                                      |
| `page/src/layouts.ts`                      | What each layout makes of a note's Markdown, and what it needs                                                                                  |
| `page/src/themes.ts`, `page/src/fonts.css` | The themes, the colours worked out from them, and the fonts                                                                                     |
| `page/src/i18n.ts`                         | Every word, in English and French; who sees a map is said in one place                                                                          |
| `page/src/*.vue`                           | The page, in Vue, on [`office-ext-sdk`](https://www.npmjs.com/package/office-ext-sdk): Undo, faces, pointers and the text of a note are its own |
| `apps/ctoup_map_canvas/index.html`         | The page as Office takes it, which `npm run build` writes                                                                                       |
| `test/browser/`                            | The page in Chromium and WebKit, with a page that stands for Office                                                                             |

> Note: a map keeps ids and places, never a title or a text of Office. Its elements have no field for one, and a test checks it.

## Limits

| What                                     | At most                                 | In                                      |
| ---------------------------------------- | --------------------------------------- | --------------------------------------- |
| Maps of a team                           | 40                                      | `LIMIT.maps`                            |
| Elements of all its maps, and their size | 5,000 and 2 MB                          | `LIMIT.elements`, `LIMIT.bytes`         |
| Things and arrows of a map               | 300 and 500                             | `LIMIT.things`, `LIMIT.arrows`          |
| Stories of a map, and their steps        | 10 and 100                              | `LIMIT.stories`, `LIMIT.steps`          |
| A note; a name; what an image shows      | 2,000, 80 and 200 characters            | `LIMIT.note`, `LIMIT.name`, `LIMIT.alt` |
| The number of Number and Key figures     | 12 characters                           | `MAX_NUMBER`                            |
| Entries of a list, by layout             | 2 to 16                                 | `LIST_LIMIT`, `BOX_LIMIT`               |
| The fonts in the page                    | 400 KB                                  | `test/themes.spec.ts`                   |
| Themes of a team                         | 10                                      | `LIMIT.themes` in `page/src/model.ts`   |
| Images of a note; in Gallery; in Logos   | 12; 2 to 6; 2 to 12                     | `LIMIT.images`, `PICTURES_LIMIT`        |
| Images of a team's maps                  | 100, 25 MB each when given, 500 KB kept | Office itself                           |
| A `.canvas` file                         | 1 MB                                    | `MAX_FILE`                              |

> Note: Office itself enforces the 5,000 elements, the 2 MB, the steps of a story, and the characters of a note and a name.

## Work on it

1. Run `make install`, then `make test`. `make` alone lists every command.
   Check: the tests pass, and `apps/ctoup_map_canvas/index.html` is written.
2. Run `make test-browser`.
   Check: it says `passed` for both browsers.
3. Run `make dev OFFICE=<address of a test organization>`, and select **Allow** in the browser.
   Check: **Map** is in the menu. Ctrl+C removes it.

> Note: a version of the two packages that npm does not have yet: `make install PACKAGES=<folder of their .tgz>`.

> Note: to give the address once for all: `git config office.address <address>`.

> Note: it needs `office-ext-sdk` 0.5.0 and `office-ext` 0.3.0, and an Office that has them.

## Add a theme or a font

1. A theme: add it to `THEMES` in `page/src/themes.ts`, and its name and a few words to `builtIn` in `i18n.ts`, in both languages.
2. A font: put its Latin and Latin extended `.woff2` files, and its licence as `<name>.OFL.txt`, in `page/src/fonts/`. Name them in `fonts.css`, in `FONTS`, and in the notice of `page/index.html`.
3. Run `make test-all`.
   Check: no colour is under 4.5:1, and the fonts are under 400 KB.

## Release a version

1. Raise `version` in `extension.json` and `package.json`.
2. Push. Check: **test** is green under **Actions**.
3. Run `make submit OFFICE=<address of your Office>`, and paste the provider's key, or have it in `OFFICE_PROVIDER_KEY`.
   Check: it prints `Submitted:`.

## License

AGPLv3: see [LICENSE](LICENSE). Copyright (C) 2026 CTO UP.
