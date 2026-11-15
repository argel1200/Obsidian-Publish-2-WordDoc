import os
import sys
import httpx
import click
import re
import io
import json
import time
import hashlib
import datetime
import xml.etree.ElementTree as ET
import mistune
from email.utils import parsedate_to_datetime
from bs4 import BeautifulSoup
from dotenv import load_dotenv, find_dotenv
from argel1200.utilities import logging_init, open_file
from typing import List, Optional, Dict, Any
from urllib.parse import urljoin, urlparse, quote, unquote
import docx.image
from docx import Document
from docx.image.image import BaseImageHeader
from docx.image.exceptions import UnrecognizedImageError
from docx.shared import Inches, Pt
from PIL import Image
from anytree import Node, RenderTree, LevelOrderIter

# Initialize logging
logging_init()
import logging
logger = logging.getLogger(__name__)


class WebpImageHeader(BaseImageHeader):
    """WEBP header parser for python-docx.

    python-docx (through at least 1.2.0) has no WEBP parser, so add_picture()
    raises UnrecognizedImageError on raw WEBP even though modern Word renders
    it fine. Registering this class in docx.image.SIGNATURES lets us embed
    WEBP bytes as-is instead of transcoding to PNG.
    """

    @classmethod
    def from_stream(cls, stream):
        stream.seek(0)
        header = stream.read(30)
        fourcc = header[12:16]
        if fourcc == b"VP8X":  # extended: 24-bit LE canvas size, stored minus one
            px_width = int.from_bytes(header[24:27], "little") + 1
            px_height = int.from_bytes(header[27:30], "little") + 1
        elif fourcc == b"VP8L":  # lossless: 14-bit fields packed after 0x2F signature byte
            bits = int.from_bytes(header[21:25], "little")
            px_width = (bits & 0x3FFF) + 1
            px_height = ((bits >> 14) & 0x3FFF) + 1
        elif fourcc == b"VP8 ":  # lossy: 14-bit LE fields after the frame start code
            px_width = int.from_bytes(header[26:28], "little") & 0x3FFF
            px_height = int.from_bytes(header[28:30], "little") & 0x3FFF
        else:
            raise UnrecognizedImageError(f"unknown WEBP variant {fourcc!r}")
        return cls(px_width, px_height, 72, 72)

    @property
    def content_type(self):
        return "image/webp"

    @property
    def default_ext(self):
        return "webp"


docx.image.SIGNATURES = tuple(docx.image.SIGNATURES) + ((WebpImageHeader, 8, b"WEBP"),)

class DocxRenderer(mistune.HTMLRenderer):
    """
    Mistune renderer that produces a python-docx document.
    We'll actually use a custom logic to add elements to the document.
    Since mistune is designed to produce strings, we'll store the results or 
    manually handle the document additions.
    """
    def __init__(self, doc: Document, client: httpx.Client, base_img_url: str):
        super().__init__()
        self.doc = doc
        self.client = client
        self.base_img_url = base_img_url

    def heading(self, text, level, **attrs):
        self.doc.add_heading(text, level=level)
        return ""

    def paragraph(self, text):
        # We don't want to add the text if it's already added by nested elements
        # But mistune's render is usually bottom-up.
        # This is tricky with python-docx.
        # Instead of using mistune's renderer directly for the whole document,
        # we'll use a more direct approach or a custom AST-based walker.
        pass

# Image compression levels, selected with --image-compression.
#   max_width:     downscale wider images to this many pixels (None = never resize).
#                  Images are placed 6" wide, so 1200px ~ 200 DPI, 800px ~ 133 DPI.
#                  Regardless of level, images are also shrunk to fit WEBP's
#                  16383px side limit (still ~2700 DPI at 6").
#   lossy_all:     encode every image as lossy WEBP, including PNG/GIF/BMP/TIFF
#                  sources that would otherwise get lossless WEBP.
#   quality:       WEBP quality for lossy encodes.
#   recompress_webp: re-encode WEBP sources even when no resize is needed.
IMAGE_COMPRESSION_LEVELS: Dict[str, Dict[str, Any]] = {
    "low":        {"max_width": None, "lossy_all": False, "quality": 85, "recompress_webp": False},
    "medium":     {"max_width": 1200, "lossy_all": False, "quality": 85, "recompress_webp": False},
    "high":       {"max_width": 1000, "lossy_all": True,  "quality": 82, "recompress_webp": True},
    "aggressive": {"max_width": 800,  "lossy_all": True,  "quality": 75, "recompress_webp": True},
}
DEFAULT_IMAGE_COMPRESSION = "high"
WEBP_MAX_SIDE = 16383


def compress_image(img: Image.Image, original_data: io.BytesIO, src: str,
                   level: str = DEFAULT_IMAGE_COMPRESSION) -> io.BytesIO:
    """Downscale and/or re-encode a Pillow image as WEBP for smaller docx output.

    Behaviour depends on ``level`` (see IMAGE_COMPRESSION_LEVELS). Lossless
    sources (PNG/GIF/BMP/TIFF) become lossless WEBP unless the level is lossy
    for everything; JPEG and WEBP sources become lossy WEBP. Images are never
    upscaled; images over WEBP's 16383px side limit are shrunk to fit. Returns
    the original stream unchanged if there is nothing to do, the conversion
    fails, or the result comes out no smaller than the original.
    """
    settings = IMAGE_COMPRESSION_LEVELS[level]
    max_width = settings["max_width"]
    scale = min(1.0, WEBP_MAX_SIDE / img.width, WEBP_MAX_SIDE / img.height)
    if max_width is not None:
        scale = min(scale, max_width / img.width)
    needs_resize = scale < 1.0
    # Shrinking is mandatory (not just preferred) when the source won't fit in WEBP
    fits_webp = img.width <= WEBP_MAX_SIDE and img.height <= WEBP_MAX_SIDE

    if img.format == 'WEBP' and not needs_resize and not settings["recompress_webp"]:
        original_data.seek(0)
        return original_data

    try:
        frame = img
        if frame.mode not in ('RGB', 'RGBA'):
            has_alpha = frame.mode in ('LA', 'PA') or 'transparency' in frame.info
            frame = frame.convert('RGBA' if has_alpha else 'RGB')
        full_frame = frame
        if needs_resize:
            new_size_px = (min(WEBP_MAX_SIDE, max(1, round(img.width * scale))),
                           min(WEBP_MAX_SIDE, max(1, round(img.height * scale))))
            frame = frame.resize(new_size_px, Image.Resampling.LANCZOS)
            if not fits_webp:
                logger.info(f"Image {src} exceeds WEBP's {WEBP_MAX_SIDE}px limit, shrinking to fit")

        lossless = img.format in ('PNG', 'GIF', 'BMP', 'TIFF') and not settings["lossy_all"]
        quality = settings["quality"]
        converted = io.BytesIO()
        frame.save(converted, format='WEBP', lossless=lossless, quality=quality)
        if needs_resize and lossless and fits_webp:
            # Downscaling anti-aliases hard edges (text, UI lines in screenshots),
            # adding many new colours that lossless coding handles poorly, so the
            # smaller image can encode larger. Keep whichever is smaller.
            full_res = io.BytesIO()
            full_frame.save(full_res, format='WEBP', lossless=True, quality=quality)
            if full_res.getbuffer().nbytes < converted.getbuffer().nbytes:
                logger.info(f"Downscaled lossless WEBP of {src} was larger than full-res, keeping full resolution")
                converted, frame, needs_resize = full_res, full_frame, False
        if not lossless and img.format in ('PNG', 'GIF', 'BMP', 'TIFF'):
            # Forced lossy (lossy_all): flat graphics/simple screenshots can still
            # be smaller lossless, which is also sharper, so take it when it wins.
            lossless_try = io.BytesIO()
            frame.save(lossless_try, format='WEBP', lossless=True, quality=quality)
            if lossless_try.getbuffer().nbytes < converted.getbuffer().nbytes:
                converted, lossless = lossless_try, True
        original_size = original_data.getbuffer().nbytes
        new_size = converted.getbuffer().nbytes
        if new_size >= original_size:
            logger.info(f"WEBP conversion of {src} not smaller ({new_size} >= {original_size}), keeping {img.format}")
            original_data.seek(0)
            return original_data
        resize_note = f", resized {img.width}x{img.height} -> {frame.width}x{frame.height}" if needs_resize else ""
        logger.info(f"Converted {img.format} to WEBP ({'lossless' if lossless else f'lossy q{quality}'}{resize_note}): "
                    f"{original_size} -> {new_size} bytes for {src}")
        converted.seek(0)
        return converted
    except Exception as e:
        logger.warning(f"WEBP conversion failed for {src}, keeping {img.format}: {e}")
        original_data.seek(0)
        return original_data


def add_markdown_to_doc(doc: Document, md_text: str, client: httpx.Client, base_img_url: str, img_cache: Dict[str, str] = None, heading_shift: int = 0, strip_title: Optional[str] = None, image_compression: str = DEFAULT_IMAGE_COMPRESSION) -> None:
    """Parses markdown and adds it to the docx document.

    If ``strip_title`` is given, the first markdown heading in the body whose
    text (after normalization) matches it will be dropped. This handles the
    Obsidian convention where the filename is the page title, so an in-body
    ``# Title`` heading that repeats it is redundant.
    """
    img_cache = img_cache or {}
    # Pre-process Obsidian wikilinks and images
    # Handle both ![[image.png]] and ![[image.png|alias]]
    md_text = re.sub(r'!\[\[(.*?)(?:\|.*?)?\]\]', r'![](\1)', md_text)

    # Handle standard markdown images with spaces in filenames
    # ![](Ways of Magic banner.jpg) -> ![](Ways%20of%20Magic%20banner.jpg)
    def encode_md_image(match):
        alt = match.group(1)
        url = match.group(2)
        # Log for debugging
        # logger.debug(f"Encoding MD image: alt='{alt}', url='{url}'")
        if ' ' in url and not url.startswith(('http://', 'https://')):
            # quote(url) might not be enough if it's already partly encoded or has special chars
            url = quote(unquote(url))
        return f'![{alt}]({url})'

    md_text = re.sub(r'!\[(.*?)\]\((.*?)\)', encode_md_image, md_text)

    # Handle wikilinks inside headers or lists that might confuse mistune
    # [[link|text]] -> text
    md_text = re.sub(r'\[\[(?:.*?\|)?(.*?)\]\]', r'\1', md_text)

    # Use mistune's full power but get AST
    markdown = mistune.create_markdown(
        renderer=None,
        plugins=['strikethrough', 'table', 'task_lists']
    )
    ast = markdown(md_text)

    # Debug AST
    # logger.debug(f"AST for doc: {json.dumps(ast, indent=2)}")

    # Normalize for title comparison: lowercase, strip markdown emphasis,
    # wikilinks, and punctuation.
    def _norm_title(s: str) -> str:
        s = re.sub(r'[*_`~]', '', s)
        s = re.sub(r'\[\[(?:.*?\|)?(.*?)\]\]', r'\1', s)
        s = re.sub(r'[^\w\s]', '', s)
        return s.strip().lower()

    target_title_norm = _norm_title(strip_title) if strip_title else None
    title_stripped = {'done': False}

    def heading_text(node) -> str:
        """Flatten a heading node's children to plain text for comparison."""
        parts = []
        for c in node.get('children', []) or []:
            if 'children' in c:
                parts.append(heading_text(c))
            else:
                parts.append(c.get('text', c.get('raw', '')))
        return ''.join(parts)

    def walk(nodes, parent_para=None, is_bold=False, is_italic=False, is_strike=False, heading_shift=0):
        for node in nodes:
            node_type = node.get('type')
            # logger.debug(f"Processing node type: {node_type}")

            if node_type == 'heading':
                # Drop the first heading in the body that matches the page
                # title — Obsidian uses the filename as the title, so an
                # in-body `# Title` is a redundant duplicate.
                if target_title_norm and not title_stripped['done']:
                    if _norm_title(heading_text(node)) == target_title_norm:
                        logger.info(f"Stripped redundant in-body title heading for '{strip_title}'")
                        title_stripped['done'] = True
                        continue
                    # First heading we saw didn't match — stop looking so we
                    # never strip a legitimate section heading further down.
                    title_stripped['done'] = True

                level = node.get('level', 1)

                # Adjust internal headings to be sub-headings of the page.
                # If page is level 2, its H1 should be level 3, etc.
                p = doc.add_heading('', level=min(level + heading_shift, 9))
                walk(node.get('children', []), parent_para=p, is_bold=is_bold, is_italic=is_italic, is_strike=is_strike)

            elif node_type == 'paragraph':
                p = doc.add_paragraph()
                walk(node.get('children', []), parent_para=p, is_bold=is_bold, is_italic=is_italic, is_strike=is_strike)

            elif node_type == 'text':
                text = node.get('text', node.get('raw', ''))
                if parent_para:
                    run = parent_para.add_run(text)
                    if is_bold: run.bold = True
                    if is_italic: run.italic = True
                    if is_strike: run.font.strike = True
                else:
                    if text.strip():
                        p = doc.add_paragraph()
                        run = p.add_run(text)
                        if is_bold: run.bold = True
                        if is_italic: run.italic = True
                        if is_strike: run.font.strike = True

            elif node_type == 'strong':
                walk(node.get('children', []), parent_para=parent_para, is_bold=True, is_italic=is_italic, is_strike=is_strike)

            elif node_type == 'emphasis':
                walk(node.get('children', []), parent_para=parent_para, is_bold=is_bold, is_italic=True, is_strike=is_strike)

            elif node_type == 'strikethrough':
                walk(node.get('children', []), parent_para=parent_para, is_bold=is_bold, is_italic=is_italic, is_strike=True)

            elif node_type == 'link':
                # Walk children to handle formatting inside links
                walk(node.get('children', []), parent_para=parent_para, is_bold=is_bold, is_italic=is_italic, is_strike=is_strike)

            elif node_type == 'image':
                src = node.get('attrs', {}).get('url') or node.get('link') or ""
                original_src = unquote(src)

                # Resolve path using cache if not absolute
                if not src.startswith(('http://', 'https://')):
                    if original_src in img_cache:
                        src = f"{base_img_url}/{quote(img_cache[original_src])}"
                    elif src in img_cache:
                        src = f"{base_img_url}/{quote(img_cache[src])}"
                    else:
                        # Try to find if any cache key ends with this filename
                        filename = os.path.basename(original_src)
                        found = False
                        for cache_filename, cache_path in img_cache.items():
                            if cache_filename == filename:
                                src = f"{base_img_url}/{quote(cache_path)}"
                                found = True
                                break
                        if not found:
                            src = f"{base_img_url}/{quote(original_src)}"

                try:
                    logger.info(f"Downloading image: {src} (original: {original_src})")
                    # Use a generous timeout for images
                    resp = client.get(src, timeout=30.0)
                    if resp.status_code == 200:
                        image_data = io.BytesIO(resp.content)
                        # Use Pillow to check it's a valid image and get dimensions
                        try:
                            with Image.open(image_data) as img:
                                image_data.seek(0)
                                # Try to scale image to fit page width (6 inches is safe)
                                width_px, height_px = img.size
                                img_format = img.format
                                logger.info(f"Image {src} opened: {width_px}x{height_px}, format: {img_format}")

                                image_data = compress_image(img, image_data, src, image_compression)

                                doc.add_picture(image_data, width=Inches(6))
                                logger.info(f"Successfully added image: {src}")
                        except Exception as img_err:
                            logger.error(f"Image {src} could not be processed: {img_err}", exc_info=True)
                            # Add the text of the image as fallback
                            if parent_para:
                                parent_para.add_run(f" [Image: {src}] ")
                            else:
                                doc.add_paragraph(f"[Image: {src}]")
                    else:
                        logger.warning(f"Failed to fetch image {src}: {resp.status_code}")
                except Exception as e:
                    logger.error(f"Error downloading image {src}: {e}", exc_info=True)

            elif node_type == 'list':
                ordered = node.get('attrs', {}).get('ordered', False)
                style = 'List Number' if ordered else 'List Bullet'
                for item in node.get('children', []):
                    if item.get('type') == 'list_item':
                        # List items contain paragraphs usually
                        p = doc.add_paragraph(style=style)
                        walk(item.get('children', []), parent_para=p)

            elif node_type == 'codespan':
                text = node.get('text', node.get('raw', ''))
                if parent_para:
                    run = parent_para.add_run(text)
                    run.font.name = 'Courier New'
                else:
                    p = doc.add_paragraph()
                    run = p.add_run(text)
                    run.font.name = 'Courier New'

            elif node_type == 'block_code':
                text = node.get('text', node.get('raw', ''))
                p = doc.add_paragraph(text)
                # Set a monospaced font
                for run in p.runs:
                    run.font.name = 'Courier New'

            elif node_type == 'block_quote':
                p = doc.add_paragraph(style='Quote') if 'Quote' in [s.name for s in doc.styles] else doc.add_paragraph()
                # For blockquotes, we might want to indent it manually if the style doesn't exist
                if not 'Quote' in [s.name for s in doc.styles]:
                    p.paragraph_format.left_indent = Pt(30)
                walk(node.get('children', []), parent_para=p)

            elif node_type == 'table':
                # Table handling can be complex, but let's do a basic one
                rows = node.get('children', [])
                if rows:
                    # Determine max columns
                    max_cols = 0
                    for row in rows:
                        cells = row.get('children', [])
                        max_cols = max(max_cols, len(cells))

                    table = doc.add_table(rows=0, cols=max_cols)
                    table.style = 'Table Grid'
                    for row_node in rows:
                        row_cells = table.add_row().cells
                        for i, cell_node in enumerate(row_node.get('children', [])):
                            if i < max_cols:
                                cell_p = row_cells[i].paragraphs[0]
                                walk(cell_node.get('children', []), parent_para=cell_p)

            elif node_type in ('softbreak', 'linebreak'):
                if parent_para:
                    parent_para.add_run('\n')
                else:
                    doc.add_paragraph()

            elif node_type == 'blank_line':
                doc.add_paragraph()

            elif node_type == 'thematic_break':
                # Add a line or extra space
                doc.add_paragraph("---")

            elif node_type in ('html_block', 'block_html'):
                # Some sites use HTML blocks for content. Try to extract text.
                text_content = node.get('text', node.get('raw', ''))
                soup = BeautifulSoup(text_content, 'html.parser')
                text = soup.get_text()
                if text.strip():
                    doc.add_paragraph(text)

            elif 'children' in node:
                walk(node['children'], parent_para=parent_para, is_bold=is_bold, is_italic=is_italic, is_strike=is_strike, heading_shift=heading_shift)

    walk(ast, heading_shift=heading_shift)

# Obsidian's CDN occasionally fails to resolve or connect for a moment. Without
# retries a single blip wipes out every page in the run, since one failed
# lookup gets negative-cached by the OS resolver. HTTPTransport's retries cover
# connection-level failures (DNS included), not HTTP error statuses.
CONNECT_RETRIES = 3


def make_client(**kwargs) -> httpx.Client:
    """An httpx client that retries connection-level failures."""
    kwargs.setdefault("follow_redirects", True)
    return httpx.Client(transport=httpx.HTTPTransport(retries=CONNECT_RETRIES), **kwargs)


PAGE_FETCH_ATTEMPTS = 4  # waits 1s, 2s, 4s between attempts
RUN_LOG_TEMP = "obsidian_to_docx_run.log"  # renamed to <output>.log when the run finishes
# How recently the site may have been published before the export is flagged:
# within ERROR minutes -> logged as ERROR, within WARNING minutes -> WARNING
RECENT_PUBLISH_ERROR_MINUTES = 10
RECENT_PUBLISH_WARNING_MINUTES = 60


def fetch_page(client: httpx.Client, url: str, label: str) -> Optional[httpx.Response]:
    """GET a page's markdown, retrying on errors and non-200 responses.

    The site can briefly return errors (e.g. while it's being republished), so
    a single failure must not silently drop a page. Returns the 200 response,
    or None after logging a warning if every attempt failed.
    """
    last_problem = None
    for attempt in range(1, PAGE_FETCH_ATTEMPTS + 1):
        try:
            resp = client.get(url)
            if resp.status_code == 200:
                if attempt > 1:
                    logger.info(f"Fetched {label} on attempt {attempt}")
                return resp
            last_problem = f"HTTP {resp.status_code}"
        except Exception as e:
            last_problem = f"{type(e).__name__}: {e}"
        if attempt < PAGE_FETCH_ATTEMPTS:
            delay = 2 ** (attempt - 1)
            logger.warning(f"Fetching {label} failed ({last_problem}); retrying in {delay}s "
                           f"(attempt {attempt}/{PAGE_FETCH_ATTEMPTS})")
            time.sleep(delay)
    logger.warning(f"Giving up on {label} after {PAGE_FETCH_ATTEMPTS} attempts ({last_problem})")
    return None


def fetch_site_index(client: httpx.Client, host: str, uid: str) -> Optional[httpx.Response]:
    """Fetch the site's file index (/cache/<uid>), bypassing the CDN cache.

    The CDN can serve a copy of the index that is hours old, which would hide
    recent publishes (and newly added images). A unique query string forces a
    fresh copy. The response's Last-Modified is the site's last publish time.
    """
    url = f"https://{host}/cache/{uid}?_={time.time_ns()}"
    return fetch_page(client, url, "site index")


def http_date(resp: Optional[httpx.Response]) -> Optional[datetime.datetime]:
    """The response's Last-Modified header as a datetime, or None."""
    value = resp.headers.get("last-modified") if resp is not None else None
    try:
        return parsedate_to_datetime(value) if value else None
    except (TypeError, ValueError):
        return None


def check_publish_activity(client: httpx.Client, host: str, uid: str, target_url: str, slug: str,
                           start_published: Optional[datetime.datetime], start_index_hash: Optional[str],
                           start_pages: List[str]) -> None:
    """Log whether the site was published during, or shortly before, this export.

    There's no "publish in progress" flag, so compare the site index and
    sitemap from the start of the run with fresh copies now. A change means the
    export may mix old and new content. Logged at the end so it's easy to spot.
    """
    resp = fetch_site_index(client, host, uid)
    end_pages = get_pages_from_sitemap(target_url, slug, fallback=False)
    if resp is None or end_pages is None or start_published is None:
        logger.warning("PUBLISH CHECK: could not verify whether the site changed during the export.")
        return

    end_published = http_date(resp)
    index_changed = (end_published != start_published
                     or hashlib.sha1(resp.content).hexdigest() != start_index_hash)
    added = sorted(set(end_pages) - set(start_pages))
    removed = sorted(set(start_pages) - set(end_pages))

    fmt = "%Y-%m-%d %H:%M:%S %Z"
    if index_changed or added or removed:
        logger.critical(
            f"PUBLISH CHECK: the site was published DURING this export (last publish "
            f"{start_published:{fmt}} at the start, {end_published:{fmt}} at the end). "
            f"This document may mix old and new content. Re-run once the site has stopped changing.")
        for u in added:
            logger.critical(f"  page added during export: {unquote(urlparse(u).path)}")
        for u in removed:
            logger.critical(f"  page removed during export: {unquote(urlparse(u).path)}")
        return

    age = datetime.datetime.now(datetime.timezone.utc) - end_published
    minutes = int(age.total_seconds() // 60)
    ago = "less than a minute" if minutes < 1 else f"{minutes} minute{'s' if minutes != 1 else ''}"
    if age < datetime.timedelta(minutes=RECENT_PUBLISH_ERROR_MINUTES):
        level = logging.ERROR
    elif age < datetime.timedelta(minutes=RECENT_PUBLISH_WARNING_MINUTES):
        level = logging.WARNING
    else:
        logger.info(f"PUBLISH CHECK: no changes during the export (last publish {end_published:{fmt}}).")
        return
    logger.log(level,
        f"PUBLISH CHECK: the site was last published {ago} before this export finished "
        f"({end_published:{fmt}}). Nothing changed during the run, but updates may still be in progress; "
        f"re-run later to be sure the export is complete.")


def get_site_config(url: str) -> Dict[str, Any]:
    """Extract siteInfo and other data from the landing page."""
    try:
        with make_client() as client:
            response = client.get(url)
        response.raise_for_status()
        html = response.text
        
        site_info_match = re.search(r'window\.siteInfo=(.*?);', html)
        if not site_info_match:
            logger.error("Could not find window.siteInfo in HTML")
            return {}
        
        site_info = json.loads(site_info_match.group(1))
        return site_info
    except Exception as e:
        logger.error(f"Error getting site config: {e}")
        return {}

def get_pages_from_sitemap(url: str, site_id: str, fallback: bool = True) -> Optional[List[str]]:
    """Fetch sitemap and extract all page URLs.

    On failure, returns [url] (just the starting page) when ``fallback`` is
    true, otherwise None.
    """
    parsed = urlparse(url)
    sitemap_url = f"{parsed.scheme}://{parsed.netloc}/{site_id}/sitemap.xml"
    logger.info(f"Fetching sitemap from {sitemap_url}")
    try:
        with make_client() as client:
            response = client.get(sitemap_url)
        response.raise_for_status()
        root = ET.fromstring(response.content)
        namespace = {'ns': 'http://www.sitemaps.org/schemas/sitemap/0.9'}
        urls = [loc.text for loc in root.findall('.//ns:loc', namespace) if loc.text]
        return urls
    except Exception as e:
        logger.error(f"Failed to fetch sitemap: {e}")
        return [url] if fallback else None

def windows_style_args(args: List[str]) -> List[str]:
    """Rewrite Windows-style '/opt:value' to '/opt=value', which click understands.

    Only touches arguments that start with '/' followed by a letter, so URLs
    and drive-letter paths (C:\\...) passed as values are left alone.
    """
    return [re.sub(r'^(/[A-Za-z][\w-]*):', r'\1=', a, count=1) for a in args]


class PrefixChoice(click.Choice):
    """click.Choice that also accepts any unique, case-insensitive prefix (e.g. 'h' -> 'high')."""

    def __init__(self, choices):
        super().__init__(choices, case_sensitive=False)

    def convert(self, value, param, ctx):
        text = str(value).lower()
        matches = [c for c in self.choices if c.lower().startswith(text)] if text else []
        if len(matches) == 1:
            return matches[0]
        if len(matches) > 1 and text not in (c.lower() for c in matches):
            self.fail(f"'{value}' is ambiguous: could be {', '.join(matches)}.", param, ctx)
        return super().convert(value, param, ctx)


# Windows-style /option spellings are accepted alongside the usual --option ones.
@click.command(context_settings={"help_option_names": ["-h", "--help", "/?", "/h", "/help"],
                                 # Option names are case-insensitive (/IC, /Output), as on Windows
                                 "token_normalize_func": str.lower})
@click.argument("url", required=False)
@click.option("--output", "/output", default=None, help="Output file name. Defaults to '<site-slug>_<last-updated-timestamp>.docx'.")
@click.option("--image-compression", "--ic", "/image-compression", "/ic", type=PrefixChoice(list(IMAGE_COMPRESSION_LEVELS)),
              default=DEFAULT_IMAGE_COMPRESSION, show_default=True,
              help="Levels can be abbreviated to any unique prefix, e.g. --ic=h. "
                   "low: convert to WEBP at full resolution. "
                   "medium: also downscale to 1200px wide (~200 DPI at 6\"). "
                   "high: downscale to 1000px wide and use lossy WEBP (q82) for everything, including PNG screenshots. "
                   "aggressive: downscale to 800px wide, lossy WEBP q75.")
def main(url: Optional[str], output: Optional[str], image_compression: str):
    run_started = time.monotonic()

    # Search for .env from the current directory upward. The default searches
    # from this file's location, which is site-packages once pip-installed.
    load_dotenv(find_dotenv(usecwd=True))

    # Capture this run's full log in a file. It's written to a temporary name
    # (the output name isn't known until the end) and moved next to the .docx
    # when done; if the run dies early, the temporary log stays for diagnosis.
    log_handler = logging.FileHandler(RUN_LOG_TEMP, mode="w", encoding="utf-8")
    log_handler.setFormatter(logging.Formatter('%(asctime)s - %(levelname)s - %(message)s'))
    logging.getLogger().addHandler(log_handler)

    target_url = url or os.getenv("OBSIDIAN_URL")
    
    if not target_url:
        logger.error("No URL provided. Either pass it as an argument or set OBSIDIAN_URL in .env")
        sys.exit(1)

    logger.info(f"Starting scrape for {target_url}")
    
    site_info = get_site_config(target_url)
    if not site_info:
        logger.error("Failed to extract site configuration.")
        sys.exit(1)
    
    uid = site_info.get("uid")
    host = site_info.get("host", "publish-01.obsidian.md")
    slug = site_info.get("slug")
    
    base_access_url = f"https://{host}/access/{uid}"
    
    # Get all pages from sitemap
    page_urls = get_pages_from_sitemap(target_url, slug)
    logger.info(f"Found {len(page_urls)} pages to process.")

    # Deduplicate: Keep exactly one entry per api_path, choosing the DEEPEST hierarchy
    # (e.g., if we have 'SERIES PRIMER' and 'SETTING BIBLE/SERIES PRIMER', keep the latter)
    # This ensures each piece of content has exactly one unique path in the tree.
    pages_by_api_path = {}
    for page_url in page_urls:
        parsed_page = urlparse(page_url)
        path = parsed_page.path
        if path.startswith(f"/{slug}/"):
            page_path = path[len(slug)+2:]
        else:
            page_path = path.strip("/")

        display_path = unquote(page_path.replace("+", " "))
        hierarchy = display_path.split('/')
        
        # If this api_path is new or this path is deeper, update our mapping
        if page_path not in pages_by_api_path or len(hierarchy) > len(pages_by_api_path[page_path]['hierarchy']):
            pages_by_api_path[page_path] = {
                'url': page_url,
                'api_path': page_path,
                'display_path': display_path,
                'hierarchy': hierarchy
            }
    
    best_pages = list(pages_by_api_path.values())
    logger.info(f"Deduplicated to {len(best_pages)} unique content pages using deepest-path hierarchy.")

    # Fetch the site index: used to resolve image paths, and as the "before"
    # snapshot for the end-of-run publish check
    img_cache = {}
    start_published = None
    start_index_hash = None
    logger.info(f"Fetching site index from https://{host}/cache/{uid}")
    with make_client() as client:
        resp = fetch_site_index(client, host, uid)
    if resp is not None:
        start_published = http_date(resp)
        start_index_hash = hashlib.sha1(resp.content).hexdigest()
        logger.info(f"Site last published: {start_published}")
        try:
            cache_data = resp.json()
            for path in cache_data.keys():
                filename = os.path.basename(path)
                img_cache[filename] = path
                img_cache[path] = path
        except ValueError as e:
            logger.warning(f"Site index was not valid JSON: {e}")

    # Pre-fetching all markdown content
    logger.info("Pre-fetching all markdown content...")
    page_content_cache = {}
    api_path_map = pages_by_api_path
    
    # Also map simple names to api_paths
    name_map = {}
    for p in best_pages:
        name = p['hierarchy'][-1]
        if name not in name_map:
            name_map[name] = p['api_path']

    latest_modified: Optional[datetime.datetime] = None

    with make_client() as client:
        for p in best_pages:
            api_path = p['api_path']
            resp = fetch_page(client, f"{base_access_url}/{api_path}.md", p['display_path'])
            if resp is not None:
                page_content_cache[api_path] = resp.text
                last_mod_header = resp.headers.get("last-modified")
                if last_mod_header:
                    try:
                        page_modified = parsedate_to_datetime(last_mod_header)
                        if latest_modified is None or page_modified > latest_modified:
                            latest_modified = page_modified
                    except (TypeError, ValueError):
                        logger.warning(f"Could not parse last-modified header for {api_path}: {last_mod_header}")

    fetched, expected = len(page_content_cache), len(best_pages)
    if expected and not fetched:
        logger.error(
            f"Fetched 0 of {expected} pages from {base_access_url}. Refusing to write "
            "a document with no content - check the network/DNS and re-run."
        )
        sys.exit(1)
    if fetched < expected:
        logger.warning(f"Only pre-fetched {fetched} of {expected} pages; the rest are retried inline.")

    logger.info(f"Latest content update across all pages: {latest_modified}")

    # Step 1: Establish the static tree structure from URL paths (ONE PASS)
    # Key Invariant: The tree structure is established strictly before any BFS or content walk.
    root = Node("root", type="root", id="root")
    # nodes_map keys by normalized full path to prevent any structural duplicates.
    nodes_map = {"root": root}

    def get_or_create_node(name, parent_node, node_type="folder", data=None, node_id=None):
        if node_id in nodes_map:
            existing_node = nodes_map[node_id]
            # If we're adding page data to an existing folder node, upgrade it.
            if data and not existing_node.data:
                existing_node.data = data
                existing_node.type = "page"
            return existing_node
        
        # BEFORE creating a new node, check if we should merge with parent
        # Obsidian Pattern: Category/Category.md means the Category folder IS the page.
        if parent_node and parent_node.type == "folder" and name.lower() == parent_node.name.lower():
            if data and not parent_node.data:
                logger.info(f"Merging index page data {name} into parent folder node {parent_node.name}")
                parent_node.data = data
                parent_node.type = "page"
                # The node_id for this page is actually same as parent if we consider it a single entity
                # But we must map it so Step 1.2 current = ... works
                nodes_map[node_id] = parent_node
                return parent_node

        new_node = Node(name, parent=parent_node, type=node_type, data=data, id=node_id)
        nodes_map[node_id] = new_node
        return new_node

    # Step 1.1: Map each api_path to its deepest (most descriptive) path in the sitemap.
    # This prevents logical duplicates from appearing as separate branches.
    content_to_best_path = {}
    for p in best_pages:
        ap = p['api_path']
        if ap not in content_to_best_path or len(p['hierarchy']) > len(content_to_best_path[ap]['hierarchy']):
            content_to_best_path[ap] = p

    # Step 1.2: Build the tree using ONLY the deepest path for each piece of content.
    # We sort by hierarchy length descending to ensure deep structures are built first.
    final_paths = sorted(content_to_best_path.values(), key=lambda p: len(p['hierarchy']), reverse=True)
    
    # Track which display_paths have been assigned to nodes as their "main" page
    display_path_to_best_ap = {p['display_path']: p['api_path'] for p in content_to_best_path.values()}

    for p in final_paths:
        h = p['hierarchy']
        current = root
        for i, part in enumerate(h):
            # Cumulative path as node ID
            node_id = "/".join(h[:i+1]).lower()
            is_leaf = (i == len(h) - 1)
            
            # Check for intermediate page data
            intermediate_path_str = "/".join(h[:i+1])
            
            node_data = None
            # If this is a leaf, it definitely gets data
            if is_leaf:
                node_data = p
            else:
                # If it's an intermediate segment, check if there's a page that maps EXACTLY to this segment
                # and if this is the "best" path for that page.
                best_ap_for_this_segment = display_path_to_best_ap.get(intermediate_path_str)
                if best_ap_for_this_segment:
                    node_data = pages_by_api_path[best_ap_for_this_segment]

            node_type = "page" if node_data else "folder"
            current = get_or_create_node(part, current, node_type=node_type, data=node_data, node_id=node_id)


    # Step 2: Use BFS to determine reading order rank (Rank only)
    reading_order = []
    processed_for_order = set()

    def normalize_ap(ap):
        return unquote(ap.replace("+", " ")).lower()

    normalized_api_path_map = {normalize_ap(ap): ap for ap in api_path_map.keys()}

    home_api_path_raw = "%40HOME+LANDING+PAGE"
    home_page_info = api_path_map.get(home_api_path_raw) or api_path_map.get(unquote(home_api_path_raw))
    
    if home_page_info:
        queue = [home_page_info['api_path']]
        processed_for_order.add(normalize_ap(home_page_info['api_path']))
        
        while queue:
            current_ap = queue.pop(0)
            reading_order.append(current_ap)
            
            content = page_content_cache.get(current_ap)
            if not content: continue
            
            links = re.findall(r'(?:^|\n)[ \t]*[*-]?[ \t]*(?:\d+\.)?[ \t]*(?:#+[ \t]*)?\[\[(.*?)(?:\|.*?)?\]\]', content)
            all_other_links = re.findall(r'\[\[(.*?)(?:\|.*?)?\]\]', content)
            
            combined_links = []
            seen_in_page = set()
            for l in links + all_other_links:
                if l not in seen_in_page:
                    combined_links.append(l)
                    seen_in_page.add(l)

            for link in combined_links:
                link_unquoted = unquote(link.replace("+", " "))
                link_norm = link_unquoted.lower()
                linked_ap = None
                
                if link in api_path_map: linked_ap = link
                elif link_norm in normalized_api_path_map: linked_ap = normalized_api_path_map[link_norm]
                elif link_unquoted in name_map: linked_ap = name_map[link_unquoted]
                else:
                    name_only = link_unquoted.split('/')[-1]
                    if name_only in name_map: linked_ap = name_map[name_only]
                
                if linked_ap:
                    norm_linked = normalize_ap(linked_ap)
                    if norm_linked not in processed_for_order:
                        processed_for_order.add(norm_linked)
                        queue.append(linked_ap)

    for p in best_pages:
        if normalize_ap(p['api_path']) not in processed_for_order:
            reading_order.append(p['api_path'])

    order_map = {ap: i for i, ap in enumerate(reading_order)}

    # Step 3: Sort the static tree children by BFS rank
    def sort_node_children(node):
        def get_sort_key(child):
            pages_under = [n for n in child.descendants if n.type == 'page' and n.data]
            if child.type == 'page' and child.data:
                pages_under.append(child)
                
            if pages_under:
                return min(order_map.get(n.data['api_path'], 999999) for n in pages_under)
            return 999999

        node.children = sorted(node.children, key=get_sort_key)
        for child in node.children:
            sort_node_children(child)

    sort_node_children(root)
    for pre, _, node in RenderTree(root):
        logger.info(f"TREE: {pre}{node.name} (type={node.type}, id={node.id})")

    with open("tree_debug.txt", "w", encoding="utf-8") as f:
        for pre, _, node in RenderTree(root):
            f.write(f"{pre}{node.name} (type={node.type}, id={node.id})\n")

    # Process the tree
    doc = Document()
    # doc.add_heading("Obsidian Publish Export", 0) # Removing this to avoid level confusion

    with make_client() as client:
        processed_api_paths = set()
        processed_node_ids = set() # Track node.id to prevent duplicate headings
        missing_pages: List[str] = []

        def process_anytree_node(node, depth):
            if node.type == "root":
                for child in node.children:
                    process_anytree_node(child, 1)
                return

            name = node.name
            node_id = node.id
            is_page = node.type == 'page'
            page_data = node.data if is_page else None
            api_path = page_data['api_path'] if page_data else None

            # If this api_path has already been added to the doc, skip the entire node
            if api_path and api_path in processed_api_paths:
                logger.info(f"Skipping already processed content node {name} ({api_path})")
                return

            # Heading level strictly from node path depth
            heading_level = len(node_id.split('/'))

            # Add heading
            # Deduplicate by node.id
            # Explicit guard: folder nodes only get a heading if no node with the same node.id has been processed
            if node_id not in processed_node_ids:
                doc.add_heading(name, level=min(heading_level, 9))
                processed_node_ids.add(node_id)
            elif not is_page:
                # If it's a folder and its ID was already processed (likely as a page node), skip the heading
                logger.info(f"Skipping redundant folder heading for {name} ({node_id})")

            if is_page and api_path:
                logger.info(f"Adding content for {name} ({api_path}) at level {heading_level}")

                content = page_content_cache.get(api_path)
                if content is None:
                    resp = fetch_page(client, f"{base_access_url}/{api_path}.md", page_data['display_path'])
                    if resp is not None:
                        content = resp.text

                if content is None:
                    # Make the gap visible in the document instead of leaving an empty section
                    logger.error(f"MISSING CONTENT: {page_data['display_path']} could not be downloaded")
                    missing_pages.append(page_data['display_path'])
                    doc.add_paragraph("[Content missing: this page could not be downloaded when the document "
                                      "was generated. Re-run the export to include it.]")

                if content:
                    lines = content.split('\n')

                    # Strip YAML frontmatter if present (new source material often adds this)
                    if lines and lines[0].strip() == '---':
                        for j in range(1, len(lines)):
                            if lines[j].strip() == '---':
                                lines = lines[j + 1:]
                                break

                    # Normalize helper: lowercase, strip formatting/punctuation/whitespace
                    def _norm(s: str) -> str:
                        s = re.sub(r'[*_`~]', '', s)           # markdown emphasis
                        s = re.sub(r'\[\[(?:.*?\|)?(.*?)\]\]', r'\1', s)  # wikilinks
                        s = re.sub(r'[^\w\s]', '', s)          # punctuation/emoji-ish
                        return s.strip().lower()

                    name_norm = _norm(name)

                    # Strip ANY leading heading that matches the node name (fuzzy).
                    # Scan the first ~5 non-empty lines so a banner image or callout
                    # before the title doesn't defeat the stripper.
                    scanned = 0
                    for i, line in enumerate(lines):
                        if not line.strip():
                            continue
                        scanned += 1
                        if scanned > 5:
                            break
                        m = re.match(r'^\s*#{1,6}\s+(.*?)\s*$', line)
                        if not m:
                            # Allow skipping over images/callouts/lists while hunting for the title
                            if line.strip().startswith(('>', '-', '*', '|', '!', '[')):
                                continue
                            break
                        if _norm(m.group(1)) == name_norm:
                            lines = lines[:i] + lines[i + 1:]
                            logger.info(f"Stripped redundant title '{m.group(1)}' from {name}")
                            break

                    # Strip "navigation" lines that exist only to point at other
                    # pages in the vault. Covers two shapes:
                    #
                    #   - [[Other Page]]   (list item, possibly numbered, bold/italic)
                    #   ## [[Other Page]]  (heading whose body is just a wikilink)
                    #
                    # A line is considered a nav entry only if its meaningful
                    # content is a single wikilink whose target resolves to a
                    # page we know about (child, sibling, landing-page menu,
                    # etc.), so real prose containing an incidental wikilink is
                    # left alone.
                    child_names = {c.name.lower() for c in node.children}
                    child_names_norm = {_norm(c.name) for c in node.children}

                    # Build a set of every page name/alias we know about, so
                    # link-only headings on landing pages get stripped too.
                    known_page_names = set(child_names) | set(child_names_norm)
                    for known_ap, known_page in api_path_map.items():
                        last = known_page['hierarchy'][-1]
                        known_page_names.add(last.lower())
                        known_page_names.add(_norm(last))

                    nav_pattern = re.compile(
                        r'^[ \t]*'
                        r'(?:(?:[-*]|\d+\.)[ \t]+)?'       # optional list marker
                        r'(?:#{1,6}[ \t]+)?'               # optional heading hashes
                        r'(?:[*_]+)?'                      # optional bold/italic open
                        r'\[\[(.*?)(?:\|(.*?))?\]\]'       # the wikilink
                        r'(?:[*_]+)?'                      # optional bold/italic close
                        r'[ \t]*[:\-–—]?[ \t]*.*$'         # optional trailing descriptor
                    )
                    new_lines = []
                    for line in lines:
                        nav_match = nav_pattern.match(line)
                        if nav_match:
                            link_target = (nav_match.group(1) or '').strip()
                            link_alias = (nav_match.group(2) or '').strip()
                            candidates = {
                                link_target.split('/')[-1].lower(),
                                link_alias.lower(),
                                _norm(link_target.split('/')[-1]),
                                _norm(link_alias),
                            }
                            candidates.discard('')
                            if candidates & known_page_names:
                                logger.info(f"Stripped navigation link '{link_target}' from {name}")
                                continue
                        new_lines.append(line)
                    content = '\n'.join(new_lines).lstrip('\n')

                    add_markdown_to_doc(doc, content, client, base_access_url, img_cache, heading_shift=heading_level, strip_title=name, image_compression=image_compression)

                processed_api_paths.add(api_path)

# >>> LEVEL 4 (16 spaces) — inside `if is_page and api_path:` inside process_anytree_node
                if heading_level == 1:
                    doc.add_page_break()

# >>> LEVEL 3 (12 spaces) — inside process_anytree_node, sibling of `if is_page and api_path:`
            for child in node.children:
                process_anytree_node(child, depth + 1)

# >>> LEVEL 2 (8 spaces) — inside `with httpx.Client(...) as client:` in main(), OUTSIDE process_anytree_node
        process_anytree_node(root, 0)

        # Sanity check: every page the sitemap listed should have made it into the doc
        written = len(processed_api_paths) - len(missing_pages)
        not_in_tree = [p['display_path'] for p in best_pages if p['api_path'] not in processed_api_paths]
        if missing_pages or not_in_tree:
            logger.warning(f"INCOMPLETE EXPORT: {written} of {len(best_pages)} pages have content.")
            for path in missing_pages:
                logger.warning(f"  could not download: {path}")
            for path in not_in_tree:
                logger.warning(f"  never placed in the document: {path}")
        else:
            logger.info(f"All {len(best_pages)} pages exported with content.")

# >>> LEVEL 1 (4 spaces) — directly inside main(), OUTSIDE the `with httpx.Client` block
    doc.core_properties.title = slug
    if latest_modified:
        doc.core_properties.modified = latest_modified

    if not output:
        # Keep GMT (as sent in the last-modified headers) so the filename is
        # the same no matter whose machine generated it
        timestamp = latest_modified or datetime.datetime.now(datetime.timezone.utc)
        output = f"{slug}_{timestamp.strftime('%Y-%m-%d_%H%MZ')}.docx"

    try:
        with open_file(output, "wb") as f:
            doc.save(f)
        logger.info(f"Successfully saved document to {output}")
    except Exception as e:
        logger.error(f"Failed to save document: {e}")

    # Did the site change while we were exporting? (Logged last so it stands out.)
    with make_client() as client:
        check_publish_activity(client, host, uid, target_url, slug,
                               start_published, start_index_hash, page_urls)

    elapsed = int(time.monotonic() - run_started)
    logger.info(f"Run time: {elapsed // 60}m {elapsed % 60:02d}s")

    # Move the run log next to the document, with a matching name
    final_log = os.path.splitext(output)[0] + ".log"
    logger.info(f"Log saved to {final_log}")
    logging.getLogger().removeHandler(log_handler)
    log_handler.close()
    try:
        os.replace(RUN_LOG_TEMP, final_log)
    except OSError as e:
        logger.warning(f"Could not move log from {RUN_LOG_TEMP} to {final_log}: {e}")

def cli():
    """Console-script entry point (see pyproject.toml); also used when run directly."""
    main(args=windows_style_args(sys.argv[1:]))


# >>> LEVEL 0 (0 spaces) — MODULE LEVEL, flush left, NOT inside any function
if __name__ == "__main__":
    cli()