# Obsidian Publish → Word Doc

Scrapes an [Obsidian Publish](https://obsidian.md/publish) site and exports the
entire vault as a single Word document (`.docx`), preserving the site's
structure as nested headings, with images embedded.

## Requirements

- Python 3.13+
- `pip install -r requirements.txt`

## Configuration

Set the site to scrape in a `.env` file in the project root:

```
OBSIDIAN_URL=https://publish.obsidian.md/<site-slug>/<landing-page>
```

## Usage

```
python obsidian_to_docx.py [URL] [--output FILENAME.docx]
```

- **URL** (optional) — an Obsidian Publish page URL. Falls back to
  `OBSIDIAN_URL` from `.env` if omitted.
- **--output** (optional) — output filename. Defaults to
  `<site-slug>_<last-updated>.docx`, e.g. `my-campaign-notes_2026-01-15_0942Z.docx`.

### Output naming

The default filename ends with the newest `Last-Modified` timestamp found
across all of the site's pages, in GMT (the `Z` suffix = UTC/Zulu time). GMT is
used deliberately so the filename is identical no matter whose machine
generated it. The same timestamp is stored in the document's `modified` core
property (visible in Word under File → Info).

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

All images end up as WEBP in the document (unless conversion wouldn't help):

- **WEBP sources are embedded as-is.** python-docx has no WEBP parser and
  would reject them, so the script registers a custom `WebpImageHeader`
  (handles `VP8 `/`VP8L`/`VP8X` variants) in `docx.image.SIGNATURES`. Modern
  Word renders WEBP natively.
- **PNG/GIF/BMP/TIFF are converted to lossless WEBP** — smaller, no quality
  loss.
- **JPEG is converted to lossy WEBP (quality 85).**
- The original bytes are kept when the WEBP would be larger, the image exceeds
  WEBP's 16383px side limit, or conversion fails.

Images are downscaled to a 6-inch display width in the document (the source
resolution is preserved in the file).

## Notes / limitations

- Only works with publicly accessible Obsidian Publish sites (uses the same
  unauthenticated `access`/`cache` endpoints the site's own JS uses).
- Image links in the vault with trailing whitespace (e.g.
  `![](image.webp )`) will 404 — fix them in the vault.
- Logs are written via `argel1200.utilities.logging_init`; a `tree_debug.txt`
  file with the resolved page tree is written to the working directory on each
  run.
