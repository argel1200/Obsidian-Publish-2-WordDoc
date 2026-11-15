# Obsidian Publish → Word Doc

Scrapes an [Obsidian Publish](https://obsidian.md/publish) site and exports the
entire vault as a single Word document (`.docx`), preserving the site's
structure as nested headings, with images embedded.

## Install

Requires Python 3.13+. Install straight from GitHub as a command-line tool
(each tool gets its own isolated environment):

```
pipx install git+https://github.com/argel1200/Obsidian-Publish-2-WordDoc
```

or `uv tool install git+https://github.com/argel1200/Obsidian-Publish-2-WordDoc`.
This adds an `obsidian-to-docx` command. Upgrade later with
`pipx upgrade obsidian-publish-2-worddoc` (or `uv tool upgrade`).

To run from a clone instead: `pip install -r requirements.txt`, then
`python obsidian_to_docx.py ...`.

## Configuration

Set the site to scrape in a `.env` file in the folder you run the command from
(or any folder above it):

```
OBSIDIAN_URL=https://publish.obsidian.md/<site-slug>/<landing-page>
```

## Usage

```
obsidian-to-docx [URL] [--output FILENAME.docx] [--image-compression low|medium|high|aggressive]
```

(or `python obsidian_to_docx.py ...` from a clone)

- **URL** (optional) — an Obsidian Publish page URL. Falls back to
  `OBSIDIAN_URL` from `.env` if omitted.
- **--output** (optional) — output filename. Defaults to
  `<site-slug>_<last-updated>.docx`, e.g. `my-campaign-notes_2026-01-15_0942Z.docx`.
- **--image-compression** / **--ic** (optional, default `high`) — how hard to
  squeeze images: `low`, `medium`, `high` or `aggressive`. Any unique prefix
  works, e.g. `--ic=h` or `--ic a`. See [Image handling](#image-handling).
- **-h** / **--help** — show usage.

Windows-style options work too: `/output`, `/ic`, `/image-compression`, with
`=` or `:` before the value (`/ic:h`), and `/?` or `/h` for help. Option names
are case-insensitive (`/IC:Agg`). Note that Git Bash rewrites arguments
starting with `/` into paths, so use the `--` forms there.

### Output naming

The default filename ends with the newest `Last-Modified` timestamp found
across all of the site's pages, in GMT (the `Z` suffix = UTC/Zulu time). GMT is
used deliberately so the filename is identical no matter whose machine
generated it. The same timestamp is stored in the document's `modified` core
property (visible in Word under File → Info).

### Run log and completeness checks

Each run writes a log next to the document with the same name
(`<name>.log`). The last lines report whether the export is complete and
trustworthy:

- **Missing pages:** page downloads are retried up to 4 times. A page that
  still fails gets a visible *"[Content missing…]"* note in the document, and
  the log ends with an `INCOMPLETE EXPORT` list.
- **Publish check:** Obsidian Publish has no "publish in progress" flag, so
  the script compares the site's last-publish time and page list from the
  start of the run with fresh copies at the end:

  | Log level | Meaning |
  |---|---|
  | `CRITICAL` | The site was published *during* the export — the document may mix old and new content. Re-run once the site stops changing. |
  | `ERROR` | Published within 10 minutes before the export finished — updates may still be in progress. |
  | `WARNING` | Published within the last hour. |
  | `INFO` | No recent publishing. |

  The script never re-runs on its own (a site being updated piecemeal could
  keep it looping); re-run yourself when the site is quiet.

## How it works

1. **Site discovery** — fetches the landing page and extracts
   `window.siteInfo` (site `uid`, `host`, `slug`), then pulls
   `sitemap.xml` for the full page list and the site's image cache index.
2. **Deduplication** — Obsidian sitemaps can list the same page at multiple
   paths; each page is kept once at its deepest (most descriptive) path.
3. **Tree building** — pages are arranged into a folder/page tree from their
   URL paths. A page named the same as its parent folder (the
   `Category/Category.md` convention) is merged into the folder node.
4. **Reading order** — a breadth-first walk of wikilinks starting from the
   landing page ranks pages so chapters appear in the order the site links
   them, not alphabetically. Unlinked pages are appended at the end.
5. **Rendering** — each page's raw markdown is fetched and converted to Word
   content via a mistune AST walk. Heading levels are shifted so each page's
   internal headings nest under its position in the tree.

### Content cleanup

To make the export read like a book rather than a website, the converter:

- strips YAML frontmatter;
- drops a page's leading in-body title heading when it duplicates the page
  name (fuzzy match, tolerant of emphasis/emoji/banner images above it);
- removes navigation-only lines — list items or headings whose sole content is
  a wikilink to another known page (real prose containing incidental wikilinks
  is left alone);
- converts remaining wikilinks to plain text.

### Image handling

All images end up as WEBP in the document (unless conversion wouldn't help).
Every image is displayed 6 inches wide; `--image-compression` controls how
much resolution and quality is actually stored:

| Level | Max width stored | PNG/GIF/BMP/TIFF | JPEG / WEBP |
|---|---|---|---|
| `low` | full resolution | lossless WEBP | JPEG → lossy WEBP q85; WEBP as-is |
| `medium` | 1200px (~200 DPI) | lossless WEBP | lossy WEBP q85 if resized, else as `low` |
| `high` (default) | 1000px (~167 DPI) | lossy WEBP q82 | lossy WEBP q82 |
| `aggressive` | 800px (~133 DPI) | lossy WEBP q75 | lossy WEBP q75 |

- Images are never upscaled.
- Images over WEBP's 16383px side limit are shrunk to fit at every level
  (still ~2700 DPI at 6", so no visible loss).
- For lossless sources, whichever is smaller wins: downscaled vs full
  resolution (downscaling sharp screenshots can *increase* lossless size), and
  under `high`/`aggressive`, lossy vs lossless (flat graphics are often
  smaller lossless).
- The original bytes are kept when the WEBP would be larger or conversion
  fails.
- python-docx has no WEBP parser and would reject WEBP, so the script
  registers a custom `WebpImageHeader` (handles `VP8 `/`VP8L`/`VP8X` variants)
  in `docx.image.SIGNATURES`. Modern Word renders WEBP natively.

## Notes / limitations

- Only works with publicly accessible Obsidian Publish sites (uses the same
  unauthenticated `access`/`cache` endpoints the site's own JS uses).
- Image links in the vault with trailing whitespace (e.g.
  `![](image.webp )`) will 404 — fix them in the vault.
- Logs are written via `argel1200.utilities.logging_init`; a `tree_debug.txt`
  file with the resolved page tree is written to the working directory on each
  run.
