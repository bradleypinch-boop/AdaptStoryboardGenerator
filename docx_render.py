"""DOCX rendering utilities: HTML->docx, styles, labels, images, asset metadata."""
from __future__ import annotations

import os
import re
import html
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.oxml.ns import qn

from bs4.element import NavigableString, Tag
try:
    from bs4 import BeautifulSoup
except ImportError as e:
    raise ImportError("Missing dependency: beautifulsoup4. Install with: pip install beautifulsoup4 lxml") from e

def _html_to_text(s: str) -> str:
    if not s:
        return ""
    soup = BeautifulSoup(s, "lxml")
    text = soup.get_text("\n")
    text = html.unescape(text)
    text = re.sub(r"\n[ \t]+\n", "\n\n", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def _is_probably_html(s: str) -> bool:
    if not s or not isinstance(s, str):
        return False
    # Heuristic: detect common block/inline tags we care about
    return bool(re.search(r"<\s*(p|ul|ol|li|br|strong|b|em|i|div|span|a)\b", s, flags=re.I))


def _add_label_html(doc: Document, label: str, html: str) -> None:
    """
    Writes a label (bold) then renders html beneath it as true Word paragraphs/lists.
    If it fails Falls back to (none) if empty.
    """
    if not html or not isinstance(html, str) or not html.strip():
        _add_label_value(doc, label, "(none)")
        return

    # Write label line (bold label, no forced value on same line)
    p = doc.add_paragraph()
    r = p.add_run(f"{label}:")
    r.bold = True

    # Render HTML below label
    _render_html_to_docx(doc, html)
    
    '''
    I found that the HTML was not being auto changed to real text in the 
    output. I had first assumed 
    that BeautifulSoup would automaticly do but not so I had to add 
    the lines below do it did not so I had to convert the mark up to real text'''


def _render_html_to_docx(doc: Document, html: str) -> None:
    """
    Convert a limited, storyboard-friendly subset of HTML and simple mark up to  to docx:
    - <p> => Normal paragraph
    - <ul>/<ol> + <li> => bullets/numbered lists
    - <strong>/<b> => bold runs
    - <em>/<i> => italic runs
    - <br> => line break
    - <a> => "text (url)" (simple, non-hyperlink)
    """
    if not html or not isinstance(html, str):
        return

    soup = BeautifulSoup(html, "html.parser")

    # If it's a fragment, soup.contents holds top-level nodes.
    nodes = soup.body.contents if soup.body else soup.contents

    def add_inline_runs(paragraph, node, bold=False, italic=False):
        if isinstance(node, NavigableString):
            text = str(node)
            # Avoid flooding docx with whitespace-only runs
            if text and not text.isspace():
                run = paragraph.add_run(text)
                run.bold = bold
                run.italic = italic
            return

        if not isinstance(node, Tag):
            return

        name = node.name.lower()

        if name == "br":
            paragraph.add_run().add_break()
            return

        # Propagate inline formatting state
        next_bold = bold or (name in ("strong", "b"))
        next_italic = italic or (name in ("em", "i"))

        if name == "a":
            # Simple representation: link text + (href)
            link_text = node.get_text(strip=True)
            href = node.get("href", "").strip()
            out = link_text if link_text else href
            if href and link_text:
                out = f"{link_text} ({href})"
            run = paragraph.add_run(out)
            run.bold = next_bold
            run.italic = next_italic
            return

        # Default: recurse through children
        for child in node.children:
            add_inline_runs(paragraph, child, next_bold, next_italic)

    def render_list(list_tag: Tag, ordered: bool):
        style = "List Number" if ordered else "List Bullet"
        for li in list_tag.find_all("li", recursive=False):
            # Build one paragraph per <li>
            p = doc.add_paragraph(style=style)

            # Render inline content EXCEPT nested lists (render those after)
            nested_lists = []
            for child in li.children:
                if isinstance(child, Tag) and child.name and child.name.lower() in ("ul", "ol"):
                    nested_lists.append(child)
                else:
                    add_inline_runs(p, child)

            # Render nested lists (if any) after the item
            for nl in nested_lists:
                render_list(nl, ordered=(nl.name.lower() == "ol"))

    # Walk top-level nodes
    for n in nodes:
        if isinstance(n, NavigableString):
            # Ignore whitespace-only between tags
            if not str(n).strip():
                continue
            # Stray text outside <p>: treat as a paragraph
            p = doc.add_paragraph(style="Normal")
            add_inline_runs(p, n)
            continue

        if not isinstance(n, Tag) or not n.name:
            continue

        name = n.name.lower()

        if name == "p":
            p = doc.add_paragraph(style="Normal")
            for child in n.children:
                add_inline_runs(p, child)
        elif name == "ul":
            render_list(n, ordered=False)
        elif name == "ol":
            render_list(n, ordered=True)
        elif name in ("div", "span"):
            # Container: render its children at this level
            for child in n.children:
                if isinstance(child, Tag) and child.name and child.name.lower() in ("p", "ul", "ol"):
                    # Let the main loop logic handle these structures
                    # by calling _render_html_to_docx recursively on the child's HTML
                    _render_html_to_docx(doc, str(child))
                else:
                    # Inline/stray: paragraph
                    p = doc.add_paragraph(style="Normal")
                    add_inline_runs(p, child)
        else:
            # Unknown tag: best-effort paragraph
            p = doc.add_paragraph(style="Normal")
            add_inline_runs(p, n)


def _normalize_relpath(rel: str) -> str:
    rel = (rel or "").strip()
    rel = rel.lstrip("/\\")
    rel = rel.replace("\\", "/")
    return rel


def _set_base_doc_styles(doc: Document) -> None:
    style = doc.styles["Normal"]
    style.font.name = "Arial"
    style._element.rPr.rFonts.set(qn("w:eastAsia"), "Arial")
    style.font.size = Pt(11)

    for section in doc.sections:
        section.top_margin = Inches(0.7)
        section.bottom_margin = Inches(1)
        section.left_margin = Inches(0.8)
        section.right_margin = Inches(0.8)


def _apply_heading_styles(doc: Document) -> None:
    font_name = "Arial"  # I choose Arial for consistancy

    # Set per-heading sizes
    sizes = {
        "Heading 1": 16,
        "Heading 2": 15,
        "Heading 3": 14,
        "Heading 4": 13,
		
    }

    # Set per-heading colors (RGB)
    colors = {
        "Heading 1": RGBColor(112, 48, 160),
        "Heading 2": RGBColor(31, 73, 125),   
        "Heading 3": RGBColor(0, 112, 192),  
        "Heading 4": RGBColor(128, 130, 64),
		
    }
	
    spacing = {
        "Heading 1": (10, 0),  # (before, after) in points
        "Heading 2": (10, 0),
        "Heading 3": (10, 0),
        "Heading 4": (10, 0),
		
    }

    for style_name in ("Heading 1", "Heading 2", "Heading 3", "Heading 4"):
        st = doc.styles[style_name]
        st.font.name = font_name
        st.font.size = Pt(sizes[style_name])
        st.font.bold = True

        # Apply per-heading color
        st.font.color.rgb = colors[style_name]


def _apply_default_doc_styles(doc: Document) -> None:
    # Normal style: remove extra paragraph spacing
    normal = doc.styles["Normal"]

    pf = normal.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)           # key: no trailing spacing
    pf.line_spacing = 1.0            # optional: keep readable


def _add_label_value(doc: Document, label: str, value: str) -> None:
    p = doc.add_paragraph()
    r = p.add_run(f"{label}: ")
    r.bold = True
    p.add_run(value if value else "(none)")
    doc.add_paragraph("") 


def _asset_meta_from_relpath(assets: Dict[str, Any], relpath: str) -> Optional[Dict[str, str]]:
    if not relpath:
        return None
    fname = os.path.basename(relpath)
    meta = assets.get(fname)
    if not meta:
        return None
    original = (meta.get("title") or "").strip()
    original_basename = os.path.basename(original) if original else ""
    desc = (meta.get("description") or "").strip()
    return {
        "hash_filename": fname,
        "original": original_basename or original or fname,
        "description": desc
    }


def _add_image_block(doc: Document, extract_root: Path, assets: Dict[str, Any], relpath: str, alt_text: str = "", logger: Optional[UILogger]=None) -> None:
    """
    Insert image metadata + embed the image if available and supported.
    """
    if not relpath:
        _add_label_value(doc, "Adapt Image File SCORM Location", "(none)")
        return

    relpath_n = _normalize_relpath(relpath)
    _add_label_value(doc, "Adapt Image File SCORM Location", relpath_n)

    meta = _asset_meta_from_relpath(assets, relpath_n)
    if meta:
        _add_label_value(doc, "Original Image file Adapt Asset Name", f"{meta['original']}" + (f" Image Description in Metatag: {meta['description']}" if meta["description"] else ""))
    else:
        _add_label_value(doc, "Original Image file Adapt Asset Name", os.path.basename(relpath_n))

    _add_label_value(doc, "Alt text", alt_text or "(none)")
    doc.add_paragraph("")
    abs_path = extract_root / relpath_n
    ext = abs_path.suffix.lower()
    supported = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".webp"}

    if abs_path.exists() and ext in supported:
        try:
            doc.add_picture(str(abs_path), width=Inches(3.5))
        except Exception as e:
            _add_label_value(doc, "Image embed warning", f"Could not embed image ({abs_path.name}): {e}")
            if logger:
                logger.warn(f"Could not embed image {abs_path.name}: {e}")
    else:
        _add_label_value(doc, "Image embed warning", "Image file not found or unsupported format.")
        if logger:
            logger.warn(f"Image not embedded (missing/unsupported): {relpath_n}")


def _lookup_asset_title_desc_by_src(src: str, assets: Dict[str, Any]) -> Tuple[Optional[str], Optional[str]]:
    """
    I was asked about the real title and location of the img and media files
    Some are not available if the scorm file was create more than a year ago.
    SO given a SCORM asset path like 'course/en/assets/<hash>.mp4',
    return (title, description - meta tag from the file) from assets.json when available.

    Handles common assets.json shapes:
      - flat dict: { "<hash>.mp4": { "title": "...", "description": "..." }, ... }
      - nested dict under keys like 'assets' or 'files'
      - list of asset dicts (fallback scan)
    """
    if not src or not isinstance(src, str):
        return (None, None)

    filename = os.path.basename(src.strip())
    if not filename:
        return (None, None)

    def pull(meta: Any) -> Tuple[Optional[str], Optional[str]]:
        if isinstance(meta, dict):
            t = meta.get("title")
            d = meta.get("description")
            return (t if isinstance(t, str) and t.strip() else None,
                    d if isinstance(d, str) and d.strip() else None)
        return (None, None)

    # 1) Flat mapping (matches your excerpt) :contentReference[oaicite:3]{index=3}
    if isinstance(assets, dict) and filename in assets:
        return pull(assets.get(filename))

    # 2) Common nested containers
    if isinstance(assets, dict):
        for k in ("assets", "files", "_assets", "items"):
            container = assets.get(k)
            if isinstance(container, dict) and filename in container:
                return pull(container.get(filename))

    # 3) List-form fallback (scan for objects with matching src or _id)
    def scan_list(lst: List[Any]) -> Tuple[Optional[str], Optional[str]]:
        for obj in lst:
            if not isinstance(obj, dict):
                continue
            # match by src basename
            s = obj.get("src")
            if isinstance(s, str) and os.path.basename(s) == filename:
                return pull(obj)
            # some shapes may store key-ish ids
            oid = obj.get("_id") or obj.get("id")
            if oid and str(oid) == filename:
                return pull(obj)
        return (None, None)

    if isinstance(assets, dict):
        for k in ("assets", "files", "_assets", "items"):
            container = assets.get(k)
            if isinstance(container, list):
                res = scan_list(container)
                if res != (None, None):
                    return res

    return (None, None)
