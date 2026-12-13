"""Object-level and per-page render diff between two versions of a deck.

Two independent signals are reported:

1. *object-level*: shape records (id/name/type/text/geometry/chart/picture)
   are compared per slide.  A change on slide N cannot hide a change on
   another slide.
2. *render-level*: each slide is rasterised and average-hash compared, so
   visual drift that does not show up in the text model (e.g. moved art) is
   still detected.

The caller passes the *allowed* change set (the edit plan); anything outside it
is flagged as an unintended change.
"""

from __future__ import annotations

import io
from pathlib import Path
from typing import Any, Dict, List, Optional

from pptx import Presentation
from PIL import Image

from . import pptx_common as C


def _hash_png(png: Path) -> str:
    try:
        return C.avg_hash(Image.open(png))
    except Exception:
        return "err"


def _shape_diff(
    before: List[Dict[str, Any]], after: List[Dict[str, Any]]
) -> Dict[str, Any]:
    bmap = {str(sh.get("shape_id")): sh for sh in before if sh.get("shape_id") is not None}
    amap = {str(sh.get("shape_id")): sh for sh in after if sh.get("shape_id") is not None}
    bkeys, akeys = set(bmap), set(amap)
    removed = sorted(bkeys - akeys)
    added = sorted(akeys - bkeys)
    changed = []
    for k in sorted(bkeys & akeys):
        b, a = bmap[k], amap[k]
        if _record_fingerprint(b) != _record_fingerprint(a):
            changed.append(
                {
                    "shape_id": k,
                    "shape_name": a.get("shape_name"),
                    "before": b,
                    "after": a,
                }
            )
    return {"removed": removed, "added": added, "changed": changed}


def _record_fingerprint(rec: Dict[str, Any]) -> str:
    return C.fingerprint_of_slide([rec])


def _slide_text(before: Dict[str, Any]) -> str:
    return C.norm_text(before.get("notes", ""))


def diff_decks(
    before_pptx: Path,
    after_pptx: Path,
    workdir: Path,
    allowed: Optional[List[Dict[str, Any]]] = None,
    render_dir: Optional[Path] = None,
) -> Dict[str, Any]:
    """Compare two decks; return structured diff + unintended-change verdict."""
    render_dir = render_dir or workdir / "render_diff"
    render_dir.mkdir(parents=True, exist_ok=True)
    before_inv = C.inventory_deck(before_pptx, workdir)
    after_inv = C.inventory_deck(after_pptx, workdir)

    before_prs = Presentation(str(before_pptx))
    after_prs = Presentation(str(after_pptx))

    slides = []
    n = max(len(before_inv["slides"]), len(after_inv["slides"]))
    for i in range(n):
        b = before_inv["slides"][i] if i < len(before_inv["slides"]) else {"shapes": [], "notes": ""}
        a = after_inv["slides"][i] if i < len(after_inv["slides"]) else {"shapes": [], "notes": ""}
        obj = _shape_diff(b.get("shapes", []), a.get("shapes", []))
        notes_changed = C.norm_text(b.get("notes", "")) != C.norm_text(a.get("notes", ""))
        render_changed = False
        render_hash_b = render_hash_a = None
        if i < len(before_prs.slides) and i < len(after_prs.slides):
            pb = render_dir / f"before_{i + 1:02d}.png"
            pa = render_dir / f"after_{i + 1:02d}.png"
            try:
                C.render_slide_png(before_prs, before_prs.slides[i], pb)
                C.render_slide_png(after_prs, after_prs.slides[i], pa)
                render_hash_b = _hash_png(pb)
                render_hash_a = _hash_png(pa)
                render_changed = render_hash_b != render_hash_a
            except Exception as exc:  # noqa: BLE001
                render_changed = f"render-error: {exc}"
        slides.append(
            {
                "slide": i,
                "object_level": obj,
                "notes_changed": notes_changed,
                "render_changed": render_changed,
                "render_hash_before": render_hash_b,
                "render_hash_after": render_hash_a,
            }
        )

    # classify against the allowed change set
    allowed_targets = set()
    if allowed:
        for ed in allowed:
            t = ed.get("target", {})
            allowed_targets.add(
                (t.get("slide_index"), t.get("shape_id"), t.get("shape_name"))
            )

    unintended = []
    for sl in slides:
        obj = sl["object_level"]
        for k in obj["removed"]:
            unintended.append(
                {"slide": sl["slide"], "kind": "removed", "shape_id": k}
            )
        for k in obj["added"]:
            unintended.append({"slide": sl["slide"], "kind": "added", "shape_id": k})
        for ch in obj["changed"]:
            sid = int(ch["shape_id"]) if str(ch["shape_id"]).lstrip("-").isdigit() else ch["shape_id"]
            allowed_here = any(
                t[0] == sl["slide"] and (t[1] == sid or t[2] == ch.get("shape_name"))
                for t in allowed_targets
            )
            if not allowed_here:
                unintended.append(
                    {"slide": sl["slide"], "kind": "changed", "shape_id": ch["shape_id"]}
                )
        if sl["notes_changed"] and not any(
            t[0] == sl["slide"] for t in allowed_targets
        ):
            unintended.append({"slide": sl["slide"], "kind": "notes"})

    return {
        "before": str(before_pptx),
        "after": str(after_pptx),
        "slides": slides,
        "unintended": unintended,
        "verdict": "ok" if not unintended else "unintended-changes-detected",
        "allowed_targets": sorted(str(t) for t in allowed_targets),
    }
