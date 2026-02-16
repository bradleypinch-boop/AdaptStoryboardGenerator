"""Core generation pipeline: extract SCORM, load Adapt JSON, walk hierarchy, produce storyboard DOCX."""
from __future__ import annotations

import os
import re
import json
import shutil
import zipfile
import tempfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any, List, Optional, Tuple
from collections import defaultdict
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_BREAK
from docx_render import _html_to_text
from docx_render import _add_label_value, _html_to_text
from docx_render import _set_base_doc_styles, _apply_heading_styles, _apply_default_doc_styles
import handlers
from handlers import HANDLERS, _handle_unknown, _load_schemas

REQUIRED_JSON = ["course.json", "contentObjects.json", "articles.json", "blocks.json", "components.json", "assets.json"]

@dataclass
class AdaptPaths:
    extract_root: Path
    json_root: Path
    course_json: Path
    content_objects_json: Path
    articles_json: Path
    blocks_json: Path
    components_json: Path
    assets_json: Path


def _find_adapt_json_root(extract_root: Path) -> Optional[Path]:
    """
    Find the folder that contains the full set of Adapt JSON files.
    Adapt SCORM exports often place these under: course/<lang>/
    """
    candidates: List[Path] = []
    for dirpath, dirnames, filenames in os.walk(extract_root):
        fnset = set(filenames)
        if all(req in fnset for req in REQUIRED_JSON):
            candidates.append(Path(dirpath))

    if not candidates:
        return None

    # easiest way is to take the shallowest (closest to root), then shortest path length
    candidates.sort(key=lambda p: (len(p.parts), str(p).lower()))
    return candidates[0]


def _load_json(p: Path) -> Any:
    with p.open("r", encoding="utf-8") as f:
        return json.load(f)


def _natural_page_sort_key(title: str, fallback_i: int) -> Tuple[int, int]:
    # Sort pages by a leading integer "1 - Title" if present
    m = re.match(r"\s*(\d+)\s*[-–:]", title or "")
    if m:
        return (int(m.group(1)), fallback_i)
    return (9999, fallback_i)


def generate_storyboard(scorm_zip_path: Path, output_docx_path: Path, schema_path: Optional[Path], logger: UILogger) -> None:
    """
    Main end-to-end generator.
    schema_path is currently optional and not required for baseline storyboard generation.
    """
    scorm_zip_path = Path(scorm_zip_path)
    output_docx_path = Path(output_docx_path)

    if not scorm_zip_path.exists():
        raise FileNotFoundError(f"SCORM zip not found: {scorm_zip_path}")

    if output_docx_path.suffix.lower() != ".docx":
        raise ValueError("Output file must have a .docx extension.")

    out_parent = output_docx_path.parent
    out_parent.mkdir(parents=True, exist_ok=True)

    # Load optional schemas (directory or zip). This improves parsing of new/unhandled components.
    global CURRENT_SCHEMAS
    CURRENT_SCHEMAS = _load_schemas(schema_path, logger)

    logger.info(f"Extracting SCORM ZIP: {scorm_zip_path}")
    temp_dir = Path(tempfile.mkdtemp(prefix="adapt_scorm_"))
    extract_root = temp_dir / "extract"
    extract_root.mkdir(parents=True, exist_ok=True)

    try:
        with zipfile.ZipFile(scorm_zip_path, "r") as z:
            z.extractall(extract_root)

        json_root = _find_adapt_json_root(extract_root)
        if not json_root:
            raise FileNotFoundError(
                "Could not locate Adapt JSON set (course.json, contentObjects.json, articles.json, blocks.json, components.json, assets.json). "
                "This generator expects an Adapt-authored SCORM package."
            )

        logger.info(f"Found Adapt JSON root: {json_root}")

        paths = AdaptPaths(
            extract_root=extract_root,
            json_root=json_root,
            course_json=json_root / "course.json",
            content_objects_json=json_root / "contentObjects.json",
            articles_json=json_root / "articles.json",
            blocks_json=json_root / "blocks.json",
            components_json=json_root / "components.json",
            assets_json=json_root / "assets.json",
        )

        for req in REQUIRED_JSON:
            if not (paths.json_root / req).exists():
                raise FileNotFoundError(f"Missing expected Adapt JSON file: {req} in {paths.json_root}")

        course = _load_json(paths.course_json)
        content_objects = _load_json(paths.content_objects_json)
        articles = _load_json(paths.articles_json)
        blocks = _load_json(paths.blocks_json)
        components = _load_json(paths.components_json)
        assets = _load_json(paths.assets_json)

        if not isinstance(content_objects, list) or not isinstance(articles, list) or not isinstance(blocks, list) or not isinstance(components, list) or not isinstance(assets, dict):
            raise ValueError("Unexpected JSON structure. One or more Adapt JSON files are not in the expected format.")


        # ----------------------------
        # Runtime scan / diagnostics
        # ----------------------------
    
        handlers.CURRENT_JSON_ROOT = paths.json_root  # used by some handlers to resolve asset IDs into relpaths

        # Detect language folder (best-effort): course/<lang>/...
        lang = "(unknown)"
        parts = [p.lower() for p in paths.json_root.parts]
        if "course" in parts:
            ci = parts.index("course")
            if ci + 1 < len(paths.json_root.parts):
                lang = paths.json_root.parts[ci + 1]

        # Component type inventory
        comp_types = []
        for c in components:
            if isinstance(c, dict):
                comp_types.append(c.get("_component") or "(none)")
        counts = defaultdict(int)
        for t in comp_types:
            counts[str(t)] += 1

        logger.info(f"Detected course language folder: {lang}")
        logger.info(f"Component types found ({len(counts)}): " + ", ".join([f"{k}({counts[k]})" for k in sorted(counts.keys(), key=lambda x: x.lower())]))

        handled = []
        schema_fallback = []
        unknown = []
        for t in counts.keys():
            if t in HANDLERS or t.lower() in HANDLERS:
                handled.append(t)
            elif t in CURRENT_SCHEMAS or t.lower() in CURRENT_SCHEMAS:
                schema_fallback.append(t)
            else:
                unknown.append(t)

        if handled:
            logger.info("Handlers will run for: " + ", ".join(sorted(set(handled), key=lambda x: x.lower())))
        if schema_fallback:
            logger.warn("Schema fallback will be used for: " + ", ".join(sorted(set(schema_fallback), key=lambda x: x.lower())))
        if unknown:
            logger.warn("Unknown fallback will be used for: " + ", ".join(sorted(set(unknown), key=lambda x: x.lower())))

        # Index maps for stable ordering if _sortOrder is absent
        idx_article = {a.get("_id"): i for i, a in enumerate(articles) if isinstance(a, dict)}
        idx_block = {b.get("_id"): i for i, b in enumerate(blocks) if isinstance(b, dict)}
        idx_component = {c.get("_id"): i for i, c in enumerate(components) if isinstance(c, dict)}
        idx_page = {p.get("_id"): i for i, p in enumerate(content_objects) if isinstance(p, dict)}

        # Parent-child maps
        articles_by_parent = defaultdict(list)
        for a in articles:
            if isinstance(a, dict):
                articles_by_parent[a.get("_parentId")].append(a)

        blocks_by_parent = defaultdict(list)
        for b in blocks:
            if isinstance(b, dict):
                blocks_by_parent[b.get("_parentId")].append(b)

        components_by_parent = defaultdict(list)
        for c in components:
            if isinstance(c, dict):
                components_by_parent[c.get("_parentId")].append(c)

        # Create doc
        doc = Document()
        _set_base_doc_styles(doc) # this manages the base styles
        _apply_default_doc_styles(doc) # this add the new helper defultstyles - normal spacing
        _apply_heading_styles(doc) # this is to apply the heading new defualts

        course_title = course.get("displayTitle") or course.get("title") or "Untitled course"
        doc.add_paragraph(f"Module: {course_title}", style="Title")

        desc = _html_to_text(course.get("description", ""))
        body = _html_to_text(course.get("body", ""))
        if desc:
            _add_label_value(doc, "Course description", desc)
        if body:
            _add_label_value(doc, "Course overview/body", body)
        _add_label_value(doc, "Source package", scorm_zip_path.name)

        if schema_path and Path(schema_path).exists():
            _add_label_value(doc, "Adapt Properties Schema (optional)", str(schema_path))
        else:
            _add_label_value(doc, "Adapt Properties Schema (optional)", "(not provided)")

        doc.add_paragraph("")
        doc.add_paragraph("This StoryBoard was created with ver 49 of the Adapt Scorm Storyboard Generator./n" "")
        doc.add_paragraph("The new features include: Arail Fonts, Improved spacing, Heading placement and colors.  It also shows the native HTML output for all the Body Text and Instructions./n""It alos now shows the origional Asset tittle and metatag desciptions for the mp4 and Vtt files")
        doc.add_paragraph("Storyboard generated from Adapt SCORM File using the JSON hierarchy of \n" "Page -> Article-> -> Block -> Component. \n" "The names for the media and graphic files are referencing the Assets.json File.")
        doc.add_paragraph("This untility currently has handlers for the Following: Talk, simulation, text,graphic, media, mcq, narrative, hotgraphic, accordion, \n""hotgrid, guidedtour, quicknav,gmcq, matching, openTextInput, slider, assessment results.")
        doc.add_paragraph("").add_run().add_break(WD_BREAK.PAGE)

        # Pages (Lessons)
        course_id = course.get("_id")
        pages = [p for p in content_objects if isinstance(p, dict) and p.get("_type") == "page" and (course_id is None or p.get("_parentId") == course_id)]
        if not pages:
            # Fallback: any pages
            pages = [p for p in content_objects if isinstance(p, dict) and p.get("_type") == "page"]

        pages_sorted = sorted(
            pages,
            key=lambda p: _natural_page_sort_key(p.get("title", ""), idx_page.get(p.get("_id"), 9999))
        )

        logger.info(f"Pages found: {len(pages_sorted)}")

        for p_i, page in enumerate(pages_sorted, 1):
            lesson_title = (page.get("title") or "").strip() or "(untitled lesson)"
            doc.add_paragraph(f"Lesson: {lesson_title}", style="Heading 1")

            page_body = _html_to_text(page.get("body", ""))
            if page_body:
                _add_label_value(doc, "Lesson body", page_body)
                doc.add_paragraph("")

            # Articles
            arts = articles_by_parent.get(page.get("_id"), [])
            arts_sorted = sorted(
                arts,
                key=lambda a: (a.get("_sortOrder") if isinstance(a, dict) and a.get("_sortOrder") is not None else idx_article.get(a.get("_id"), 9999))
            )

            for art in arts_sorted:
                art_title = (art.get("title") or "").strip() or "(untitled article)"
                doc.add_paragraph(f"Article: {art_title}", style="Heading 2")

                art_body = _html_to_text(art.get("body", ""))
                if art_body:
                    _add_label_value(doc, "Article body", art_body)
                    doc.add_paragraph("")

                # Blocks
                blks = blocks_by_parent.get(art.get("_id"), [])
                blks_sorted = sorted(
                    blks,
                    key=lambda b: (b.get("_sortOrder") if isinstance(b, dict) and b.get("_sortOrder") is not None else idx_block.get(b.get("_id"), 9999))
                )

                for blk in blks_sorted:
                    blk_title = (blk.get("title") or blk.get("displayTitle") or "").strip() or "(untitled block)"
                    doc.add_paragraph(f"Block: {blk_title}", style="Heading 3")

                    blk_body = _html_to_text(blk.get("body", ""))
                    if blk_body:
                        _add_label_value(doc, "Block body", blk_body)
                        """removed to improve spacing in the document doc.add_paragraph("")"""

                    # Components
                    comps = components_by_parent.get(blk.get("_id"), [])
                    comps_sorted = sorted(
                        comps,
                        key=lambda c: (c.get("_sortOrder") if isinstance(c, dict) and c.get("_sortOrder") is not None else idx_component.get(c.get("_id"), 9999))
                    )

                    for comp in comps_sorted:
                        ctype = comp.get("_component")
                        # Dispatch: explicit handler > schema-driven fallback > unknown fallback
                        if ctype in HANDLERS:
                            handler = HANDLERS[ctype]
                            handler(doc, extract_root, assets, comp, logger)
                        elif isinstance(ctype, str) and ctype.lower() in HANDLERS:
                            handler = HANDLERS[ctype.lower()]
                            handler(doc, extract_root, assets, comp, logger)
                        elif isinstance(ctype, str) and ctype in CURRENT_SCHEMAS:
                            _schema_render_component(doc, extract_root, assets, comp, CURRENT_SCHEMAS[ctype], logger)
                        elif isinstance(ctype, str) and ctype.lower() in CURRENT_SCHEMAS:
                            _schema_render_component(doc, extract_root, assets, comp, CURRENT_SCHEMAS[ctype.lower()], logger)
                        else:
                            _handle_unknown(doc, extract_root, assets, comp, logger)
                        doc.add_paragraph("")

            if p_i < len(pages_sorted):
                doc.add_paragraph("").add_run().add_break(WD_BREAK.PAGE)

        logger.info(f"Saving storyboard: {output_docx_path}")
        doc.save(str(output_docx_path))
        logger.info("Storyboard generation complete.")

    finally:
        # Cleanup temp extraction
        try:
            shutil.rmtree(temp_dir, ignore_errors=True)
        except Exception:
            pass