"""Component handlers for Adapt components.

All handler functions live here to preserve the existing dispatch/ordering semantics.
"""
from __future__ import annotations

import json
import os
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from docx import Document
from docx.shared import Inches

# Import rendering helpers (kept identical behavior)
from docx_render import (
    _html_to_text,
    _is_probably_html,
    _add_label_html,
    _render_html_to_docx,
    _add_label_value,
    _add_image_block,
    _lookup_asset_title_desc_by_src,
    _normalize_relpath,
)


CURRENT_JSON_ROOT = Path('.')
CURRENT_JSON_ROOT = None  # set by generator at runtime

def _component_heading(doc: Document, comp: Dict[str, Any]) -> None:
    ctype = comp.get("_component", "(unknown)")
    layout = comp.get("_layout") or comp.get("_layoutName") or ""
    line = f"Component: {ctype}" + (f" — {layout}" if layout else "")
    doc.add_paragraph(line, style="Heading 4")
    title = (comp.get("title") or comp.get("displayTitle") or "").strip()
    doc.add_paragraph(title if title else "(no component title)", style="Intense Quote")


def _add_common_fields(doc: Document, comp: Dict[str, Any]) -> None:
    body_raw = comp.get("body", "")
    if _is_probably_html(body_raw):
        _add_label_html(doc, "Body text", body_raw)
        # doc.add_paragraph("")
    else:
        _add_label_value(doc, "Body text", _html_to_text(body_raw) or "(none)")
        # doc.add_paragraph("")
    instr_raw = comp.get("instruction", "")
    if _is_probably_html(instr_raw):
        _add_label_html(doc, "Instructions", instr_raw)
        # doc.add_paragraph("")
    else:
        _add_label_value(doc, "Instructions", _html_to_text(instr_raw) or "(none)")


def _handle_text(doc: Document, extract_root: Path, assets: Dict[str, Any], comp: Dict[str, Any], logger: UILogger) -> None:
    _component_heading(doc, comp)
    _add_common_fields(doc, comp)


def _handle_graphic(doc: Document, extract_root: Path, assets: Dict[str, Any], comp: Dict[str, Any], logger: UILogger) -> None:
    _component_heading(doc, comp)
    _add_common_fields(doc, comp)
    g = comp.get("_graphic") or {}
    rel = g.get("large") or g.get("small") or g.get("src") or ""
    alt = g.get("alt", "")
    _add_image_block(doc, extract_root, assets, rel, alt, logger)
    """removed to improve spacing in the document doc.add_paragraph("")"""


def _handle_media(doc: Document, extract_root: Path, assets: Dict[str, Any], comp: Dict[str, Any], logger: UILogger) -> None:
    _component_heading(doc, comp)
    _add_common_fields(doc, comp)

    m = comp.get("_media") or {}

    # rebuild with a richer "Media files" section that includes original title/description from assets.json
    media_lines: List[str] = []

    def add_media_line(label: str, src: str) -> None:
        if not src or not isinstance(src, str):
            return
        src = src.strip()
        if not src:
            return

        title, desc = _lookup_asset_title_desc_by_src(src, assets)
        # Base path line
        media_lines.append(f"{label}: {src}")
        # Human/original name and description (if available) :contentReference[oaicite:4]{index=4}
        if title:
            media_lines.append(f"  Original name (title): {title}")
        if desc:
            media_lines.append(f"  Description: {desc}")

    # Used all posible media keys to future proof (this handler prints these but without metadata) :contentReference[oaicite:5]{index=5}
    for k in ["mp4", "webm", "ogv", "mp3", "poster", "source"]:
        if m.get(k):
            add_media_line(k, m.get(k))

    # Closed captions list (cc) — include VTT title/description too.  I was unable to get the content of the vtt file to print :contentReference[oaicite:6]{index=6}
    cc_list = m.get("cc") or []
    if isinstance(cc_list, list):
        for cc in cc_list:
            if isinstance(cc, dict):
                lang = (cc.get("srclang") or "").strip()
                src = (cc.get("src") or "").strip()
                if src:
                    add_media_line(f"cc ({lang})" if lang else "cc", src)

    _add_label_value(doc, "Media files", "\n".join(media_lines) if media_lines else "(none)")
    doc.add_paragraph("")

    # Transcript settings/body (unchanged from the current handler) :contentReference[oaicite:7]{index=7}
    tr = comp.get("_transcript")
    if isinstance(tr, dict):
        _add_label_value(
            doc,
            "Transcript settings",
            f"Inline: {tr.get('_inlineTranscript', False)}; External: {tr.get('_externalTranscript', False)}"
        )
        """removed to improve spacing in the document doc.add_paragraph("")"""
        t_body = _html_to_text(tr.get("inlineTranscriptBody", ""))
        if t_body:
            _add_label_value(doc, "Transcript (inline)", t_body)
            """removed to improve spacing in the document doc.add_paragraph("")"""
    elif isinstance(tr, str):
        _add_label_value(doc, "Transcript", _html_to_text(tr))
        """removed to improve spacing in the document doc.add_paragraph("")"""


def _handle_mcq(doc: Document, extract_root: Path, assets: Dict[str, Any], comp: Dict[str, Any], logger: UILogger) -> None:
    _component_heading(doc, comp)
    _add_common_fields(doc, comp)

    items = comp.get("_items") or []
    if isinstance(items, list) and items:
        doc.add_paragraph("Options", style="Normal")
        for i, it in enumerate(items, 1):
            if not isinstance(it, dict):
                continue
            txt = _html_to_text(it.get("text", ""))
            should = it.get("_shouldBeSelected", None)
            fb = _html_to_text(it.get("feedback", ""))
            line = f"{i}. {txt or '(blank)'}"
            if should is True:
                line += " [Correct]"
            elif should is False:
                line += " [Incorrect]"
            doc.add_paragraph(line, style="List Bullet")
            if fb:
                _add_label_value(doc, "Option feedback", fb)
        doc.add_paragraph("")

    fb = comp.get("_feedback") or {}
    if isinstance(fb, dict) and fb:
        corr = _html_to_text(fb.get("correct", ""))
        inc = fb.get("_incorrect") or {}
        pc = fb.get("_partlyCorrect") or {}
        inc_final = _html_to_text((inc.get("final") if isinstance(inc, dict) else "") or "")
        inc_notfinal = _html_to_text((inc.get("notFinal") if isinstance(inc, dict) else "") or "")
        pc_final = _html_to_text((pc.get("final") if isinstance(pc, dict) else "") or "")

        _add_label_value(doc, "Feedback (correct)", corr or "(none)")
        _add_label_value(doc, "Feedback (incorrect - final)", inc_final or "(none)")
        if inc_notfinal:
            _add_label_value(doc, "Feedback (incorrect - not final)", inc_notfinal)
        if pc_final:
            _add_label_value(doc, "Feedback (partly correct - final)", pc_final)
        """removed to improve spacing in the document doc.add_paragraph("")"""


def _handle_gmcq(doc: Document, extract_root: Path, assets: Dict[str, Any], comp: Dict[str, Any], logger: UILogger) -> None:
  
    _component_heading(doc, comp)
    _add_common_fields(doc, comp)

    # Optional layout hint
    cols = comp.get("_columns")
    if cols is not None:
        _add_label_value(doc, "Columns", str(cols))

    items = comp.get("_items") or []
    if isinstance(items, list) and items:
        doc.add_paragraph("Options", style="Normal")
        for i, it in enumerate(items, 1):
            if not isinstance(it, dict):
                continue
            txt = _html_to_text(it.get("text", ""))
            should = it.get("_shouldBeSelected", None)
            fb = _html_to_text(it.get("feedback", ""))
            line = f"{i}. {txt or '(blank)'}"
            if should is True:
                line += " [Correct]"
            elif should is False:
                line += " [Incorrect]"
            doc.add_paragraph(line, style="List Bullet")

            g = it.get("_graphic") or {}
            if isinstance(g, dict):
                rel = g.get("large") or g.get("small") or g.get("src") or ""
                alt = g.get("alt", "")
                # resolve potential asset-id style refs
                rel2 = _resolve_asset_ref_to_relpath(extract_root, CURRENT_JSON_ROOT, assets, rel) if rel else ""
                if rel2:
                    _add_image_block(doc, extract_root, assets, rel2, alt, logger)

            if fb:
                _add_label_value(doc, "Option feedback", fb)
        """removed to improve spacing in the document doc.add_paragraph("")"""

    _render_standard_question_feedback(doc, comp)


def _handle_matching(doc: Document, extract_root: Path, assets: Dict[str, Any], comp: Dict[str, Any], logger: UILogger) -> None:
  
    _component_heading(doc, comp)
    _add_common_fields(doc, comp)

    items = comp.get("_items") or []
    if not isinstance(items, list):
        items = []

    _add_label_value(doc, "Matching items", str(len(items)))
    """removed to improve spacing in the document doc.add_paragraph("")"""

    for i, it in enumerate(items, 1):
        if not isinstance(it, dict):
            continue
        prompt = _html_to_text(it.get("text", ""))
        p = doc.add_paragraph(style="List Number")
        rr = p.add_run(f"Item {i}: {prompt or '(blank)'}")
        rr.bold = True

        opts = it.get("_options") or []
        if isinstance(opts, list) and opts:
            for j, opt in enumerate(opts, 1):
                if not isinstance(opt, dict):
                    continue
                ot = _html_to_text(opt.get("text", ""))
                correct = opt.get("_isCorrect", None)
                line = f"{j}. {ot or '(blank)'}"
                if correct is True:
                    line += " [Correct]"
                doc.add_paragraph(line, style="List Bullet")
        else:
            _add_label_value(doc, "Options", "(none)")

        doc.add_paragraph("")

    _render_standard_question_feedback(doc, comp)


def _handle_open_text_input(doc: Document, extract_root: Path, assets: Dict[str, Any], comp: Dict[str, Any], logger: UILogger) -> None:
   
    _component_heading(doc, comp)
    _add_common_fields(doc, comp)

    placeholder = _maybe_html(comp.get("placeholder", "")) if comp.get("placeholder") else ""
    model = _html_to_text(comp.get("modelAnswer", "")) if comp.get("modelAnswer") else ""
    allowed = comp.get("_allowedCharacters")
    remaining = _maybe_html(comp.get("remainingCharactersText", "")) if comp.get("remainingCharactersText") else ""
    saved = _maybe_html(comp.get("savedMessage", "")) if comp.get("savedMessage") else ""

    if placeholder:
        _add_label_value(doc, "Placeholder", placeholder)
    if allowed is not None:
        _add_label_value(doc, "Allowed characters", str(allowed))
    if remaining:
        _add_label_value(doc, "Remaining characters text", remaining)
    if saved:
        _add_label_value(doc, "Saved message", saved)
    if model:
        _add_label_value(doc, "Model answer", model)

    doc.add_paragraph("")


def _handle_slider(doc: Document, extract_root: Path, assets: Dict[str, Any], comp: Dict[str, Any], logger: UILogger) -> None:
   
    _component_heading(doc, comp)
    _add_common_fields(doc, comp)

    _add_label_value(doc, "Scale start", str(comp.get("_scaleStart", "(none)")))
    _add_label_value(doc, "Scale end", str(comp.get("_scaleEnd", "(none)")))
    _add_label_value(doc, "Scale step", str(comp.get("_scaleStep", "(none)")))
    _add_label_value(doc, "Label start", _maybe_html(comp.get("labelStart", "")) or "(none)")
    _add_label_value(doc, "Label end", _maybe_html(comp.get("labelEnd", "")) or "(none)")

    if comp.get("_correctAnswer") is not None:
        _add_label_value(doc, "Correct answer", str(comp.get("_correctAnswer")))
    if comp.get("_correctRange") is not None:
        _add_label_value(doc, "Correct range", str(comp.get("_correctRange")))

    attempts = comp.get("_attempts")
    if attempts is not None:
        _add_label_value(doc, "Attempts", str(attempts))

    doc.add_paragraph("")

    _render_standard_question_feedback(doc, comp)


def _handle_assessment_results(doc: Document, extract_root: Path, assets: Dict[str, Any], comp: Dict[str, Any], logger: UILogger) -> None:
   
    _component_heading(doc, comp)
    _add_common_fields(doc, comp)

    ass_id = comp.get("_assessmentId") or comp.get("_assessmentID") or ""
    if ass_id:
        _add_label_value(doc, "Assessment ID", str(ass_id))

    _add_label_value(doc, "Visible before completion", str(comp.get("_isVisibleBeforeCompletion", False)))
    _add_label_value(doc, "Reset type", str(comp.get("_resetType", "(none)")))

    retry = comp.get("_retry") or {}
    if isinstance(retry, dict) and retry:
        btn = retry.get("button") or ""
        route = retry.get("_routeToAssessment")
        if btn:
            _add_label_value(doc, "Retry button text", _maybe_html(btn))
        if route is not None:
            _add_label_value(doc, "Route to assessment on retry", str(route))
        rf = _html_to_text(retry.get("feedback", "")) if retry.get("feedback") else ""
        if rf:
            _add_label_value(doc, "Retry feedback", rf)

    completion_body = _html_to_text(comp.get("_completionBody", "")) if comp.get("_completionBody") else ""
    if completion_body:
        _add_label_value(doc, "Completion body template", completion_body)

    bands = comp.get("_bands") or []
    if not isinstance(bands, list):
        bands = []

    _add_label_value(doc, "Number of result bands", str(len(bands)))
    """removed to improve spacing in the document doc.add_paragraph("")"""

    for i, b in enumerate(bands, 1):
        if not isinstance(b, dict):
            continue
        score = b.get("_score")
        allow = b.get("_allowRetry")
        fb = _html_to_text(b.get("feedback", "")) if b.get("feedback") else ""

        p = doc.add_paragraph(style="List Number")
        rr = p.add_run(f"Band {i}: score ≥ {score if score is not None else '(none)'}")
        rr.bold = True

        if allow is not None:
            _add_label_value(doc, "Allow retry", str(bool(allow)))
        if fb:
            _add_label_value(doc, "Band feedback", fb)

        doc.add_paragraph("")


def _handle_narrative(doc: Document, extract_root: Path, assets: Dict[str, Any], comp: Dict[str, Any], logger: UILogger) -> None:
    _component_heading(doc, comp)
    _add_common_fields(doc, comp)

    items = comp.get("_items") or []
    if not isinstance(items, list):
        items = []

    _add_label_value(doc, "Narrative panels", str(len(items)))
    """removed to improve spacing in the document doc.add_paragraph("")"""

    for i, it in enumerate(items, 1):
        if not isinstance(it, dict):
            continue
        p = doc.add_paragraph()
        r = p.add_run(f"Panel {i}: {(it.get('title') or '').strip() or '(no title)'}")
        r.bold = True

        body = _html_to_text(it.get("body", ""))
        if body:
            _add_label_value(doc, "Panel body", body)
        strap = _html_to_text(it.get("strapline", ""))
        if strap:
            _add_label_value(doc, "Panel strapline", strap)

        g = it.get("_graphic") or {}
        if isinstance(g, dict):
            rel = g.get("src") or g.get("large") or g.get("small") or ""
            alt = g.get("alt", "")
            if rel:
                _add_image_block(doc, extract_root, assets, rel, alt, logger)

        doc.add_paragraph("")


def _handle_accordion(doc: Document, extract_root: Path, assets: Dict[str, Any], comp: Dict[str, Any], logger: UILogger) -> None:
    _component_heading(doc, comp)
    _add_common_fields(doc, comp)

    items = comp.get("_items") or []
    if not isinstance(items, list):
        items = []

    _add_label_value(doc, "Accordion items", str(len(items)))
    """removed to improve spacing in the document doc.add_paragraph("")"""

    for i, it in enumerate(items, 1):
        if not isinstance(it, dict):
            continue
        p = doc.add_paragraph()
        r = p.add_run(f"Accordion {i}: {(it.get('title') or '').strip() or '(no title)'}")
        r.bold = True

        body = _html_to_text(it.get("body", ""))
        _add_label_value(doc, "Accordion body", body or "(none)")

        g = it.get("_graphic") or {}
        if isinstance(g, dict):
            rel = g.get("src") or ""
            alt = g.get("alt", "")
            if rel:
                _add_image_block(doc, extract_root, assets, rel, alt, logger)

        doc.add_paragraph("")


def _handle_hotgraphic(doc: Document, extract_root: Path, assets: Dict[str, Any], comp: Dict[str, Any], logger: UILogger) -> None:
    _component_heading(doc, comp)
    _add_common_fields(doc, comp)

    g = comp.get("_graphic") or {}
    if isinstance(g, dict):
        base_rel = g.get("src") or ""
        _add_image_block(doc, extract_root, assets, base_rel, g.get("alt", ""), logger)
        doc.add_paragraph("")

    items = comp.get("_items") or []
    if not isinstance(items, list):
        items = []

    _add_label_value(doc, "Hotspots", str(len(items)))
    """removed to improve spacing in the document doc.add_paragraph("")"""

    for i, it in enumerate(items, 1):
        if not isinstance(it, dict):
            continue
        p = doc.add_paragraph()
        r = p.add_run(f"Hotspot {i}: {(it.get('title') or '').strip() or '(no title)'}")
        r.bold = True

        strap = _html_to_text(it.get("strapline", ""))
        if strap:
            _add_label_value(doc, "Strapline", strap)

        body = _html_to_text(it.get("body", ""))
        _add_label_value(doc, "Hotspot body", body or "(none)")

        coords = f"left: {it.get('_left', '?')}%, top: {it.get('_top', '?')}%"
        _add_label_value(doc, "Position", coords)

        ig = it.get("_graphic") or {}
        if isinstance(ig, dict):
            rel = ig.get("src") or ""
            alt = ig.get("alt", "")
            if rel:
                _add_image_block(doc, extract_root, assets, rel, alt, logger)

        doc.add_paragraph("")


def _handle_hotgrid(doc: Document, extract_root: Path, assets: Dict[str, Any], comp: Dict[str, Any], logger: UILogger) -> None:
    _component_heading(doc, comp)
    _add_common_fields(doc, comp)

    items = comp.get("_items") or []
    if not isinstance(items, list):
        items = []

    _add_label_value(doc, "Hotgrid items", str(len(items)))
    """removed to improve spacing in the document doc.add_paragraph("")"""

    for i, it in enumerate(items, 1):
        if not isinstance(it, dict):
            continue
        p = doc.add_paragraph()
        r = p.add_run(f"Hotgrid tile {i}: {(it.get('title') or '').strip() or '(no title)'}")
        r.bold = True

        body = _html_to_text(it.get("body", ""))
        _add_label_value(doc, "Tile body", body or "(none)")

        g = it.get("_graphic") or {}
        if isinstance(g, dict):
            rel = g.get("src") or ""
            alt = g.get("alt", "")
            if rel:
                _add_image_block(doc, extract_root, assets, rel, alt, logger)

        doc.add_paragraph("")


def _handle_guidedtour(doc: Document, extract_root: Path, assets: Dict[str, Any], comp: Dict[str, Any], logger: UILogger) -> None:
    _component_heading(doc, comp)
    _add_common_fields(doc, comp)

    items = comp.get("_items") or []
    if not isinstance(items, list):
        items = []

    _add_label_value(doc, "Tour steps", str(len(items)))
    """removed to improve spacing in the document doc.add_paragraph("")"""

    for i, it in enumerate(items, 1):
        if not isinstance(it, dict):
            continue
        p = doc.add_paragraph()
        r = p.add_run(f"Step {i}: {(it.get('title') or '').strip() or '(no title)'}")
        r.bold = True

        body = _html_to_text(it.get("body", ""))
        _add_label_value(doc, "Step body", body or "(none)")

        g = it.get("_graphic") or {}
        if isinstance(g, dict):
            rel = g.get("src") or ""
            alt = g.get("alt", "")
            if rel:
                _add_image_block(doc, extract_root, assets, rel, alt, logger)

        pin = it.get("_pin") or {}
        if isinstance(pin, dict) and (pin.get("src") or pin.get("alt")):
            _add_label_value(doc, "Pin", f"{pin.get('src', '')} {pin.get('alt', '')}".strip() or "(none)")

        doc.add_paragraph("")


def _handle_talk(doc: Document, extract_root: Path, assets: Dict[str, Any], comp: Dict[str, Any], logger: UILogger) -> None:
   
    _component_heading(doc, comp)
    _add_common_fields(doc, comp)

    # Section: Characters
    p = doc.add_paragraph()
    r = p.add_run("Talk: Characters")
    r.bold = True

    chars = comp.get("_characters") or []
    if not isinstance(chars, list):
        chars = []
    _add_label_value(doc, "Number of characters", str(len(chars)))
    """removed to improve spacing in the document doc.add_paragraph("")"""

    for i, ch in enumerate(chars, 1):
        if not isinstance(ch, dict):
            continue
        name = (ch.get("name") or "").strip() or f"Character {i}"
        pos = (ch.get("position") or "").strip()

        p = doc.add_paragraph(style="Normal")
        rr = p.add_run(f"{name}" + (f" ({pos})" if pos else ""))
        rr.bold = True

        g = ch.get("_graphic") or {}
        if isinstance(g, dict) and g.get("src"):
            _add_image_block(doc, extract_root, assets, g.get("src", ""), g.get("alt", ""), logger)
        doc.add_paragraph("")

    # Section: Messages
    p = doc.add_paragraph()
    r = p.add_run("Talk: Message sequence")
    r.bold = True

    items = comp.get("_items") or []
    if not isinstance(items, list):
        items = []
    _add_label_value(doc, "Number of messages", str(len(items)))
    """removed to improve spacing in the document doc.add_paragraph("")"""

    def _resolve_speaker(it: Dict[str, Any]) -> str:
        cname = (it.get("_characterName") or "").strip()
        if cname:
            return cname

        idx_raw = it.get("_character")
        try:
            idx = int(idx_raw) if idx_raw is not None else None
        except Exception:
            idx = None

        if idx == 0:
            return "Narrator"
        if idx is not None and 1 <= idx <= len(chars):
            nm = (chars[idx-1].get("name") or "").strip()
            return nm or f"Character {idx}"
        return "(unknown speaker)"

    for i, it in enumerate(items, 1):
        if not isinstance(it, dict):
            continue

        speaker = _resolve_speaker(it)
        text = _maybe_html(it.get("text", ""))
        mp3 = it.get("_mp3") or ""
        g = it.get("_graphic") or {}

        p = doc.add_paragraph(style="List Number")
        rr = p.add_run(f"Message {i}: {speaker}")
        rr.bold = True

        _add_label_value(doc, "Dialogue", text or "(none)")
        if mp3:
            _add_label_value(doc, "Audio file (mp3)", str(mp3))
        if isinstance(g, dict) and g.get("src"):
            _add_image_block(doc, extract_root, assets, g.get("src", ""), g.get("alt", ""), logger)

        doc.add_paragraph("")


def _handle_simulation(doc: Document, extract_root: Path, assets: Dict[str, Any], comp: Dict[str, Any], logger: UILogger) -> None:
    """
     the Idea is to show enough that the user can fill out the
    fields if recreating the conponent. 
     renders each screen and interaction steps in a storyboard-friendly format,
    keeps output compact to avoid excessive page count. 
    I have been able to show too much or about what I think is needed so I do not need to show everything if more is needed later i will add.

I desided to use the Child as a way to list the steps in steps - it does look ok but I have some issues in output still
    For each Step:
      - Kept "Step X: <title>" as the main heading
      - Under it show:
          * Task label (_taskLabel) if present
          * Child titles (from nested child items / form items) when present
      - Kept key behavior fields and feedback messages
      - Kept images (screen graphic + any step-level graphic) 
I think I need to understand this component more.  I had AI help with the coding but much needed to be redone and logic managed.
    """
    _component_heading(doc, comp)
    _add_common_fields(doc, comp)

    screens = comp.get("_items") or []
    if not isinstance(screens, list):
        screens = []

    p = doc.add_paragraph()
    r = p.add_run("Simulation: Screens and steps")
    r.bold = True

    _add_label_value(doc, "Number of screens", str(len(screens)))
    """removed to improve spacing in the document doc.add_paragraph("")"""

    def _collect_child_titles(step_obj: Dict[str, Any], max_titles: int = 12) -> List[str]:
        """
        Collect nested titles/displayTitles from common containers without dumping full JSON.
        """
        found: List[str] = []
        seen = set()

        def add_title(s: Any) -> None:
            if not isinstance(s, str):
                return
            t = s.strip()
            if not t:
                return
            if t in seen:
                return
            seen.add(t)
            found.append(t)

        def scan(obj: Any, depth: int = 0) -> None:
            if obj is None or depth > 2:
                return
            if isinstance(obj, dict):
                # capture titles
                if "title" in obj:
                    add_title(obj.get("title"))
                if "displayTitle" in obj:
                    add_title(obj.get("displayTitle"))
                # continue scanning
                for v in obj.values():
                    if isinstance(v, (dict, list)):
                        scan(v, depth + 1)
            elif isinstance(obj, list):
                for it in obj:
                    scan(it, depth + 1)

        # Focus on the containers that commonly carry nested "titles"
        for k in ("_childItems", "_form", "_matchTextItems"):
            scan(step_obj.get(k), depth=0)

        # Hard cap so we never balloon
        if len(found) > max_titles:
            return found[:max_titles] + [f"(+ {len(found) - max_titles} more)"]
        return found

    for s_i, screen in enumerate(screens, 1):
        if not isinstance(screen, dict):
            continue

        title = (screen.get("title") or "").strip() or f"Screen {s_i}"
        disp = (screen.get("displayTitle") or "").strip()
        sid = (screen.get("_screenID") or "").strip()

        p = doc.add_paragraph(style="List Number")
        rr = p.add_run(f"Screen {s_i}: {title}" + (f" — {disp}" if disp and disp != title else ""))
        rr.bold = True

        if sid:
            _add_label_value(doc, "Screen ID", sid)

        body = _maybe_html(screen.get("body", ""))
        if body:
            _add_label_value(doc, "Screen body", body)

        g = screen.get("_graphic") or {}
        if isinstance(g, dict) and g.get("src"):
            _add_image_block(doc, extract_root, assets, g.get("src", ""), g.get("alt", ""), logger)

        doc.add_paragraph("")

        steps = screen.get("_childItems") or []
        if not isinstance(steps, list):
            steps = []

        p = doc.add_paragraph()
        rr = p.add_run(f"Steps for Screen {s_i}")
        rr.bold = True
        _add_label_value(doc, "Number of steps", str(len(steps)))
        """removed to improve spacing in the document doc.add_paragraph("")"""

        for st_i, step in enumerate(steps, 1):
            if not isinstance(step, dict):
                continue

            st_title = (step.get("title") or "").strip() or f"Step {st_i}"

            # Main step line (unchanged)
            p = doc.add_paragraph(style="List Bullet")
            rr = p.add_run(f"Step {st_i}: {st_title}")
            rr.bold = True

            # Under the step: Task label (requested)
            task_label = step.get("_taskLabel")
            if isinstance(task_label, str) and task_label.strip():
                _add_label_value(doc, "Task label", task_label.strip())

            # Under the step: child titles (requested)
            child_titles = _collect_child_titles(step)
            # Remove duplication of the step's own title if it appears
            child_titles = [t for t in child_titles if t.strip() and t.strip() != st_title.strip()]
            if child_titles:
                # Keep compact: one line if few, otherwise bullet-like lines
                if len(child_titles) <= 4:
                    _add_label_value(doc, "Child titles", "; ".join(child_titles))
                else:
                    _add_label_value(doc, "Child titles", str(len(child_titles)))
                    for t in child_titles:
                        pp = doc.add_paragraph(f"• {t}", style="Normal")
                        pp.paragraph_format.left_indent = Inches(0.25)

            # Compact behavioral summary (instead of dumping many fields)
            action_type = step.get("_actionType")
            click_type = step.get("_clickType") if action_type == "click" else None
            input_type = step.get("_inputType")
            go_to = step.get("_goTo")
            track_as_task = step.get("_trackAsTask")

            parts: List[str] = []
            if action_type:
                parts.append(f"Action={action_type}")
            if click_type:
                parts.append(f"Click={click_type}")
            if input_type:
                parts.append(f"Input={input_type}")
            if go_to is not None:
                parts.append(f"GoTo={go_to}")
            if isinstance(track_as_task, bool) and track_as_task:
                parts.append("TrackAsTask=True")

            if parts:
                _add_label_value(doc, "Step settings", ", ".join(parts))

            # Feedback (high value for storyboard)
            if step.get("_isFailure") is not None:
                _add_label_value(doc, "Is failure", str(step.get("_isFailure")))
            if step.get("_failureBody"):
                _add_label_value(doc, "Failure feedback", _maybe_html(step.get("_failureBody")))
            if step.get("_isSuccess") is not None:
                _add_label_value(doc, "Is success", str(step.get("_isSuccess")))
            if step.get("_successBody"):
                _add_label_value(doc, "Success feedback", _maybe_html(step.get("_successBody")))

            # Keep step-level graphic if present (some simulations attach images per step)
            sg = step.get("_graphic") or {}
            if isinstance(sg, dict) and sg.get("src"):
                _add_image_block(doc, extract_root, assets, sg.get("src", ""), sg.get("alt", ""), logger)

            # doc.add_paragraph("")

        """removed to improve spacing in the document doc.add_paragraph("")"""


def _handle_quicknav(doc: Document, extract_root: Path, assets: Dict[str, Any], comp: Dict[str, Any], logger: UILogger) -> None:
    """
    I have tried to only  the meaningful buttons labels and visible text.
    Specifically, for each button we output:
      - Label (ariaLabel when available)
      - Text (button text shown to learner)

   I have not used or printed tooltips, classes, icon settings, aria metadata beyond the label,
    and other configuration noise. I might need to rethink this for QuickNav pages that rediect showing the 
    ID of the new landing location and title if needed. 
    """
    _component_heading(doc, comp)
    _add_common_fields(doc, comp)

    buttons = comp.get("_buttons") or {}
    if not isinstance(buttons, dict) or not buttons:
        _add_label_value(doc, "QuickNav buttons", "(none)")
        """removed to improve spacing in the document doc.add_paragraph("")"""
        return

    p = doc.add_paragraph()
    r = p.add_run("QuickNav: Buttons")
    r.bold = True

    _add_label_value(doc, "Number of buttons", str(len(buttons)))
    """removed to improve spacing in the document doc.add_paragraph("")"""

    # Stable order: by configured _order when present, otherwise by key
    items = []
    for key, b in buttons.items():
        if isinstance(b, dict):
            order = b.get("_order")
            try:
                order_val = int(order) if order is not None else 9999
            except Exception:
                order_val = 9999
            items.append((order_val, str(key), b))
        else:
            items.append((9999, str(key), {}))

    items.sort(key=lambda x: (x[0], x[1].lower()))

    for _, key, b in items:
        key_disp = key.lstrip("_").strip()

        label = (b.get("ariaLabel") or b.get("label") or "").strip() if isinstance(b, dict) else ""
        text_val = b.get("text") if isinstance(b, dict) else ""
        text_clean = _maybe_html(text_val) if isinstance(text_val, str) else (str(text_val) if text_val else "")

        label_disp = label if label else (key_disp if key_disp else "(unlabeled)")

        enabled = b.get("_isEnabled") if isinstance(b, dict) else None
        enabled_disp = ""
        if isinstance(enabled, bool):
            enabled_disp = " (Enabled)" if enabled else " (Disabled)"

    # ONE paragraph per button; no numbering; label + text on same line
        p = doc.add_paragraph(style="Normal")
        r = p.add_run(f"{label_disp}{enabled_disp}: ")
        r.bold = True
        p.add_run(text_clean or "(none)")


def _handle_unknown(doc: Document, extract_root: Path, assets: Dict[str, Any], comp: Dict[str, Any], logger: UILogger) -> None:
    _component_heading(doc, comp)
    _add_common_fields(doc, comp)
    # Provide a safe compact dump of additional fields
    extras = {k: v for k, v in comp.items() if k not in {"_id","_parentId","_type","_component","title","displayTitle","body","instruction","_layout","_layoutName"}}
    snippet = json.dumps(extras, ensure_ascii=False, default=str)
    if len(snippet) > 1500:
        snippet = snippet[:1500] + "…"
    _add_label_value(doc, "Additional component data (truncated)", snippet)
   
    logger.warn(f"Unknown component type '{comp.get('_component')}'. Wrote extra fields to storyboard.")


def _render_standard_question_feedback(doc: Document, comp: Dict[str, Any]) -> None:
    """
    Render Adapt question feedback blocks that follow the standard _feedback structure used by MCQ-family components.
    """
    fb = comp.get("_feedback") or {}
    if not isinstance(fb, dict) or not fb:
        return

    corr = _html_to_text(fb.get("correct", ""))
    inc = fb.get("_incorrect") or {}
    pc = fb.get("_partlyCorrect") or {}

    inc_final = _html_to_text((inc.get("final") if isinstance(inc, dict) else "") or "")
    inc_notfinal = _html_to_text((inc.get("notFinal") if isinstance(inc, dict) else "") or "")
    pc_final = _html_to_text((pc.get("final") if isinstance(pc, dict) else "") or "")
    pc_notfinal = _html_to_text((pc.get("notFinal") if isinstance(pc, dict) else "") or "")

    _add_label_value(doc, "Feedback (correct)", corr or "(none)")
    _add_label_value(doc, "Feedback (incorrect - final)", inc_final or "(none)")
    if inc_notfinal:
        _add_label_value(doc, "Feedback (incorrect - not final)", inc_notfinal)
    if pc_final:
        _add_label_value(doc, "Feedback (partly correct - final)", pc_final)
    if pc_notfinal:
        _add_label_value(doc, "Feedback (partly correct - not final)", pc_notfinal)
    doc.add_paragraph("")


def _resolve_asset_ref_to_relpath(extract_root: Path, json_root: Path, assets: Dict[str, Any], ref: Any) -> str:
    """
    Resolve common Adapt asset references into a relpath that exists inside the extracted SCORM.
    Supports:
      - direct relpaths like 'course/en/assets/<hash>.png'
      - assetId strings that match keys in assets.json (hash filenames)
      - dicts like {'_id': '<hash>.png'} or {'id': ...}
    """
    if not ref:
        return ""

    # direct string path
    if isinstance(ref, str):
        s = ref.strip()
        if not s:
            return ""
        # If it already looks like a path, keep it.
        if "/" in s or "\\" in s:
            return _normalize_relpath(s)

        # If it's a hash filename that exists in assets.json, build the path under json_root/assets/
        if s in assets:
            candidate = (json_root / "assets" / s)
            if candidate.exists():
                return _normalize_relpath(str(candidate.relative_to(extract_root)))

        # If no extension, try to find a matching key (rare but possible)
        if "." not in s:
            for k in assets.keys():
                if k.startswith(s):
                    candidate = (json_root / "assets" / k)
                    if candidate.exists():
                        return _normalize_relpath(str(candidate.relative_to(extract_root)))
        return s

    # dict asset reference
    if isinstance(ref, dict):
        for k in ("_id", "id", "src"):
            if ref.get(k):
                return _resolve_asset_ref_to_relpath(extract_root, json_root, assets, ref.get(k))
    return ""


def _load_schemas(schema_path: Optional[Path], logger: Optional[UILogger]=None) -> Dict[str, Dict[str, Any]]:
    """
    This loads the Adapt Properties Schema files (e.g., talk-properties.schema, simulation-properties.schema).
    Accepts either:
      - a directory containing *.schema files, or
      - a ZIP file containing *.schema files (in any subfolder)
    Returns: {component_name: schema_json} It is used to tidy the data does not work well yet.
    """
    schemas: Dict[str, Dict[str, Any]] = {}
    if not schema_path:
        return schemas

    schema_path = Path(schema_path)
    if not schema_path.exists():
        if logger:
            logger.warn(f"Schema path does not exist: {schema_path}")
        return schemas

    tmp_dir: Optional[Path] = None
    try:
        root = schema_path

        if schema_path.is_file() and schema_path.suffix.lower() == ".zip":
            tmp_dir = Path(tempfile.mkdtemp(prefix="adapt_schema_"))
            with zipfile.ZipFile(schema_path, "r") as z:
                z.extractall(tmp_dir)
            root = tmp_dir

        for dirpath, _, filenames in os.walk(root):
            for fn in filenames:
                if fn.lower().endswith(".schema") and fn.lower().endswith("-properties.schema"):
                    comp = fn.lower().replace("-properties.schema", "")
                    p = Path(dirpath) / fn
                    try:
                        sj = _load_json(p)
                        if isinstance(sj, dict):
                            schemas[comp] = sj
                    except Exception as e:
                        if logger:
                            logger.warn(f"Could not read schema {p.name}: {e}")

        if logger and schemas:
            logger.info(f"Schemas loaded: {', '.join(sorted(schemas.keys()))}")
        elif logger:
            logger.info("No schema files were loaded (none found).")

        return schemas
    finally:
        # I only Keep extracted schemas only during run (clean up temp dir)
        if tmp_dir:
            try:
                shutil.rmtree(tmp_dir, ignore_errors=True)
            except Exception:
                pass


def _maybe_html(s: Any) -> str:
    if not isinstance(s, str):
        return str(s)
    # If it looks like HTML, convert; otherwise return as-is stripped.
    if "<p" in s or "<div" in s or "<br" in s or "</" in s:
        return _html_to_text(s)
    return s.strip()


def _schema_render_value(doc: Document, extract_root: Path, assets: Dict[str, Any], label: str, value: Any, logger: UILogger, depth: int = 0) -> None:
    """
    It is shouls print the  values guided by schema-aware heuristics.
    Keeps recursion shallow to avoid huge documents. Does not currently do a good job. 
    """
    if value is None:
        _add_label_value(doc, label, "(none)")
        return

    if depth > 3:
        # I had a runaway recursion so this was created to stop it after 3
        snippet = json.dumps(value, ensure_ascii=False, default=str)
        if len(snippet) > 1200:
            snippet = snippet[:1200] + "…"
        _add_label_value(doc, label, snippet)
        return

    if isinstance(value, str):
        _add_label_value(doc, label, _maybe_html(value) or "(none)")
        return

    if isinstance(value, (int, float, bool)):
        _add_label_value(doc, label, str(value))
        return

    if isinstance(value, dict):
        # for graphics 
        if "src" in value and isinstance(value.get("src"), str):
            _add_image_block(doc, extract_root, assets, value.get("src", ""), value.get("alt", ""), logger)
            return
        # if not posible lists keys
        for k, v in value.items():
            _schema_render_value(doc, extract_root, assets, f"{label}.{k}", v, logger, depth + 1)
        return

    if isinstance(value, list):
        _add_label_value(doc, label, f"(list) {len(value)} item(s)")
        for i, item in enumerate(value, 1):
            doc.add_paragraph(f"{label} [{i}]", style="Normal")
            _schema_render_value(doc, extract_root, assets, f"{label}[{i}]", item, logger, depth + 1)
        return

    # Fallback
    _add_label_value(doc, label, str(value))


def _schema_render_component(doc: Document, extract_root: Path, assets: Dict[str, Any], comp: Dict[str, Any], schema: Dict[str, Any], logger: UILogger) -> None:
    """
    Uses the schema property list to render a component in a more structured way
    than dumping the raw JSON. This is especially useful for new/unhandled components.
    """
    _component_heading(doc, comp)
    _add_common_fields(doc, comp)

    props = (schema or {}).get("properties") or {}
    if not isinstance(props, dict) or not props:
        # fallback: old behavior
        _handle_unknown(doc, extract_root, assets, comp, logger)
        return

    doc.add_paragraph("Schema-driven fields", style="Normal")
    for prop_name in props.keys():
        # Only include fields that exist in the component JSON
        if prop_name in comp:
            _schema_render_value(doc, extract_root, assets, prop_name, comp.get(prop_name), logger, depth=0)

    """removed to improve spacing in the document doc.add_paragraph("")"""
# Dispatch table (kept in one place; order is not relied upon, but contents are).

HANDLERS = {
    "text": _handle_text,
    "graphic": _handle_graphic,
    "media": _handle_media,
    "mcq": _handle_mcq,
    "gmcq": _handle_gmcq,
    "matching": _handle_matching,
    "openTextInput": _handle_open_text_input,
    "slider": _handle_slider,
    "assessmentResults": _handle_assessment_results,
    "narrative": _handle_narrative,
    "accordion": _handle_accordion,
    "hotgraphic": _handle_hotgraphic,
    "hotgrid": _handle_hotgrid,
    "guidedtour": _handle_guidedtour,
    "talk": _handle_talk,
    "simulation": _handle_simulation,
    "quicknav": _handle_quicknav,
}
