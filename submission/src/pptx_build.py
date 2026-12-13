"""Build a native, editable PPTX deck from a JSON content plan.

The deck inherits the real master and slide layouts from the supplied template
file.  Slide content is placed into the layout's actual placeholders (title,
body, picture) so the result remains editable and inherits the template
fonts/colours/footer instead of being flattened into a single image.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any, Dict, List, Optional

from pptx import Presentation
from pptx.util import Emu, Pt

from . import pptx_common as C

TITLE_PH_IDX = 0
BODY_PH_IDX = 1


def _find_layout(prs: Presentation, name: Optional[str]) -> Optional[Any]:
    if not name:
        return prs.slide_layouts[0]
    for layout in prs.slide_layouts:
        if layout.name == name:
            return layout
    # case-insensitive / substring fallback
    for layout in prs.slide_layouts:
        if layout.name and name.lower() in layout.name.lower():
            return layout
    return None


def _placeholder_of(slide: Any, idx: int) -> Optional[Any]:
    for ph in slide.placeholders:
        if ph.placeholder_format.idx == idx:
            return ph
    return None


def _set_title(slide: Any, title: str) -> None:
    ph = _placeholder_of(slide, TITLE_PH_IDX)
    if ph is None:
        # fall back to the first text-frame shape
        for sh in slide.shapes:
            if getattr(sh, "has_text_frame", False):
                sh.text_frame.text = title
                return
        raise ValueError(f"slide has no title placeholder; cannot set title {title!r}")
    ph.text_frame.text = title


def _set_body(slide: Any, items: List[Dict[str, Any]]) -> None:
    ph = _placeholder_of(slide, BODY_PH_IDX)
    if ph is None:
        if not items:
            return
        raise ValueError("slide has no body placeholder but body content was requested")
    tf = ph.text_frame
    tf.clear()
    for i, item in enumerate(items):
        text = item.get("text", "") if isinstance(item, dict) else str(item)
        level = item.get("level", 0) if isinstance(item, dict) else 0
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = text
        p.level = level


def _add_picture(slide: Any, spec: Dict[str, Any]) -> Dict[str, Any]:
    path = Path(spec["path"])
    if not path.exists():
        return {"ok": False, "error": f"image not found: {path}"}
    left = Emu(int(spec.get("left_emu", 0)))
    top = Emu(int(spec.get("top_emu", 0)))
    if "width_emu" in spec:
        width = Emu(int(spec["width_emu"]))
    else:
        width = None
    if "height_emu" in spec:
        height = Emu(int(spec["height_emu"]))
    else:
        height = None
    try:
        slide.shapes.add_picture(str(path), left, top, width=width, height=height)
        return {"ok": True}
    except Exception as exc:  # noqa: BLE001
        return {"ok": False, "error": str(exc)}


def _set_notes(slide: Any, notes: str) -> None:
    slide.notes_slide.notes_text_frame.text = notes


def build_deck(
    template: Path,
    plan: Dict[str, Any],
    out: Path,
    workdir: Path,
) -> Dict[str, Any]:
    """Create `out` from `template` + `plan`.

    plan = {
      "title": "…", "audience": "…", "duration_min": 0, "page_limit": N,
      "slides": [
        {
          "layout": "Title Slide" | null,
          "title": "…",
          "body": [{"text": "…", "level": 0}],
          "notes": "…",
          "evidence": [{"source": "…", "location": "…", "claim": "…"}],
          "figures": [{"path": "…", "left_emu": 0, "top_emu": 0, "width_emu": 0}]
        }, …
      ]
    }
    """
    if not template.exists():
        raise FileNotFoundError(f"template not found: {template}")
    prs = Presentation(str(template))
    # template usually ships with one demo slide; drop it so we control the deck
    while len(prs.slides._sldIdLst) > 0:
        sldId = prs.slides._sldIdLst[0]
        rId = sldId.get("r:id")
        if rId is not None and rId in prs.part.rels:
            prs.part.drop_rel(rId)
        prs.slides._sldIdLst.remove(sldId)

    slides_spec = plan.get("slides", [])
    warnings: List[str] = []
    manifest = []
    for i, spec in enumerate(slides_spec):
        layout = _find_layout(prs, spec.get("layout"))
        if layout is None:
            warnings.append(
                f"slide {i}: layout {spec.get('layout')!r} not found, "
                f"fell back to {prs.slide_layouts[0].name!r}"
            )
            layout = prs.slide_layouts[0]
        slide = prs.slides.add_slide(layout)
        title = spec.get("title", "")
        if title:
            try:
                _set_title(slide, title)
            except ValueError as exc:
                warnings.append(f"slide {i}: {exc}")
        body = spec.get("body", [])
        if body:
            try:
                _set_body(slide, body)
            except ValueError as exc:
                warnings.append(f"slide {i}: {exc}")
        for fig in spec.get("figures", []):
            res = _add_picture(slide, fig)
            if not res.get("ok"):
                warnings.append(f"slide {i} figure: {res.get('error')}")
        notes = spec.get("notes", "")
        if notes:
            _set_notes(slide, notes)
        manifest.append(
            {
                "index": i,
                "layout_requested": spec.get("layout"),
                "layout_used": layout.name,
                "title": title,
                "evidence": spec.get("evidence", []),
            }
        )

    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))

    # standalone evidence map for verification
    C.json_dump(
        {
            "source_deck": str(out),
            "template": str(template),
            "slides": [
                {
                    "index": m["index"],
                    "layout": m["layout_used"],
                    "evidence": m["evidence"],
                }
                for m in manifest
            ],
        },
        workdir / "evidence_map.json",
    )
    return {
        "output": str(out),
        "slide_count": len(slides_spec),
        "warnings": warnings,
        "manifest": manifest,
    }
