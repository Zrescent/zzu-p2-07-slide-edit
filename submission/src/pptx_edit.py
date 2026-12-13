"""Object-level, local edits to an existing PPTX deck.

Design rule: every mutation is addressed by *stable object identity*
(slide index + shape id / shape name / shape type), so an edit on one page can
never silently rewrite the master or unrelated pages.  Each applied edit is
recorded with its target, action, before/after and a human-readable reason.
"""

from __future__ import annotations

import copy
import json
import shutil
import time
from pathlib import Path
from typing import Any, Dict, List, Optional

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Emu

from . import pptx_common as C


# ---------------------------------------------------------------------------
# version bookkeeping
# ---------------------------------------------------------------------------

def _version_id() -> str:
    return time.strftime("%Y%m%d-%H%M%S")


def snapshot_copy(src: Path, workdir: Path, tag: str) -> Path:
    """Copy a deck into the version store and return the snapshot path."""
    store = workdir / "versions"
    store.mkdir(parents=True, exist_ok=True)
    dest = store / f"{tag}_{_version_id()}_{src.name}"
    shutil.copy2(src, dest)
    return dest


def write_changelog(workdir: Path, entries: List[Dict[str, Any]]) -> Path:
    log = workdir / "versions" / "changelog.jsonl"
    log.parent.mkdir(parents=True, exist_ok=True)
    with open(log, "a", encoding="utf-8") as fh:
        for e in entries:
            fh.write(json.dumps(e, ensure_ascii=False) + "\n")
    return log


# ---------------------------------------------------------------------------
# target resolution
# ---------------------------------------------------------------------------

def _match(shape: Any, target: Dict[str, Any]) -> bool:
    if "shape_id" in target and shape.shape_id == target["shape_id"]:
        return True
    if "shape_name" in target and shape.name == target["shape_name"]:
        return True
    if "shape_type" in target:
        try:
            wanted = str(target["shape_type"])
            actual = str(shape.shape_type)
            # shape_type prints as e.g. "CHART (3)"; accept exact or prefix
            if actual == wanted or actual.startswith(wanted + " "):
                return True
        except Exception:
            pass
    return False


def resolve_shape(prs: Presentation, target: Dict[str, Any]) -> Any:
    """Return the single shape matching `target`, or raise ValueError."""
    slide_index = target.get("slide_index")
    if slide_index is None:
        raise ValueError("edit target requires 'slide_index'")
    try:
        slide = prs.slides[slide_index]
    except IndexError:
        raise ValueError(f"slide_index {slide_index} out of range")
    matches = [sh for sh in slide.shapes if _match(sh, target)]
    if len(matches) == 0:
        raise ValueError(f"no shape matches target {target}")
    if len(matches) > 1:
        raise ValueError(
            f"ambiguous target {target}: {len(matches)} shapes match; "
            "add 'shape_id'"
        )
    return matches[0]


def _set_shape_text(shape: Any, text: str, preserve_runs: bool = False) -> str:
    """Replace text-frame content.  Returns the previous text."""
    tf = shape.text_frame
    before = tf.text
    if preserve_runs and tf.paragraphs and tf.paragraphs[0].runs:
        # keep first run's font, overwrite its text, drop remaining runs
        first = tf.paragraphs[0]
        first_run = first.runs[0]
        first_run.text = text
        # remove extra runs in the first paragraph and all later paragraphs
        for run in first.runs[1:]:
            run._r.getparent().remove(run._r)
        for p in list(tf.paragraphs[1:]):
            p._p.getparent().remove(p._p)
    else:
        tf.text = text
    return before


def _apply_edit(prs: Presentation, edit: Dict[str, Any]) -> Dict[str, Any]:
    action = edit.get("action")
    target = edit.get("target", {})
    shape = resolve_shape(prs, target)
    before_text = getattr(shape, "text", None)
    record = {
        "action": action,
        "target": {
            "slide_index": target.get("slide_index"),
            "shape_id": shape.shape_id,
            "shape_name": shape.name,
        },
        "before_text": before_text,
        "after_text": None,
    }

    if action in ("set_text", "replace_text"):
        text = edit.get("text", "")
        if not isinstance(text, str):
            raise ValueError("set_text/replace_text requires string 'text'")
        if not getattr(shape, "has_text_frame", False):
            raise ValueError(f"shape {shape.shape_id} has no text frame")
        _set_shape_text(shape, text, preserve_runs=bool(edit.get("preserve_runs")))
        record["after_text"] = shape.text_frame.text

    elif action == "delete":
        sp = shape._element
        sp.getparent().remove(sp)
        record["after_text"] = None

    elif action == "replace_chart_data":
        if not getattr(shape, "has_chart", False):
            raise ValueError(f"shape {shape.shape_id} has no chart")
        spec = edit.get("chart_data")
        if not isinstance(spec, dict):
            raise ValueError("replace_chart_data requires 'chart_data' dict")
        detail = C.replace_chart_data(shape.chart, spec)
        record["chart_before"] = detail["before"]
        record["chart_after"] = detail["after"]

    elif action == "set_notes":
        slide_index = target.get("slide_index")
        slide = prs.slides[slide_index]
        text = edit.get("text", "")
        if not isinstance(text, str):
            raise ValueError("set_notes requires string 'text'")
        before = C.slide_notes(slide)
        if not slide.has_notes_slide:
            slide.notes_slide.notes_text_frame.text = text
        else:
            slide.notes_slide.notes_text_frame.text = text
        record["before_notes"] = before
        record["after_notes"] = C.slide_notes(slide)

    else:
        raise ValueError(f"unknown action {action!r}")

    record["reason"] = edit.get("reason", "")
    return record


# ---------------------------------------------------------------------------
# main entry
# ---------------------------------------------------------------------------

def apply_edits(
    src: Path,
    edits: List[Dict[str, Any]],
    out: Path,
    workdir: Path,
    tag: str = "edit",
    backup_tag: str = "pre",
) -> Dict[str, Any]:
    """Apply a list of object-level edits to a copy of `src`.

    Returns a record with the output path, pre/post snapshots and the change
    log.  The input file is never mutated.
    """
    if not src.exists():
        raise FileNotFoundError(f"source deck not found: {src}")
    prs = Presentation(str(src))
    snapshot_copy(src, workdir, f"{tag}_{backup_tag}")

    changelog_entries: List[Dict[str, Any]] = []
    for i, edit in enumerate(edits):
        try:
            record = _apply_edit(prs, edit)
            record["edit_index"] = i
            record["ok"] = True
            record["error"] = None
        except Exception as exc:  # noqa: BLE001 - keep going, report all
            record = {
                "edit_index": i,
                "edit": edit,
                "ok": False,
                "error": str(exc),
            }
        changelog_entries.append(record)

    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))
    snapshot_copy(out, workdir, f"{tag}_post")
    write_changelog(workdir, changelog_entries)
    return {
        "output": str(out),
        "edits": changelog_entries,
        "applied": sum(1 for e in changelog_entries if e.get("ok")),
        "failed": sum(1 for e in changelog_entries if not e.get("ok")),
    }
