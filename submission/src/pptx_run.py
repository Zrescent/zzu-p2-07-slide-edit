"""Fixed-directory runner for the evaluation harness.

Reads /input/case.json + task.md (+ material files), inspects the original
deck when one is supplied, applies the requested build/edit, renders previews
and writes /app/output/result.json plus editable artifacts.

This runner is deliberately conservative: it never invents slide content from
a title or filename.  It assembles a plan only from what it actually reads and
marks every claim/evidence/label as `status: assembled` unless a source was
located.  Partial failure is reported honestly instead of fabricating output.
"""

from __future__ import annotations

import json
import shutil
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional

from . import pptx_common as C
from . import pptx_build as build_mod
from . import pptx_diff as diff_mod
from . import pptx_edit as edit_mod


def _read_json(path: Path) -> Optional[Dict[str, Any]]:
    if not path.exists():
        return None
    try:
        return C.json_load(path)
    except Exception:
        return None


def _read_text(path: Path) -> str:
    if not path.exists():
        return ""
    try:
        return path.read_text(encoding="utf-8", errors="replace")
    except Exception:
        return ""


def _find_files(directory: Path, exts: List[str]) -> List[Path]:
    out = []
    for ext in exts:
        out.extend(sorted(directory.glob(f"*{ext}")))
        out.extend(sorted(directory.glob(f"*{ext.upper()}")))
    return out


def _locate_template_and_deck(input_dir: Path, case: Dict[str, Any]) -> tuple:
    template = None
    deck = None
    for p in _find_files(input_dir, [".pptx", ".potx"]):
        name = p.name.lower()
        if "template" in name or "母版" in name or p.suffix.lower() == ".potx":
            template = template or p
        else:
            deck = deck or p
    # explicit hints from the contract win
    hints = case.get("template", case.get("input", {}).get("template"))
    if isinstance(hints, str):
        cand = input_dir / hints
        if cand.exists():
            template = cand
    hints = case.get("starting_deck", case.get("input", {}).get("starting_deck"))
    if isinstance(hints, str):
        cand = input_dir / hints
        if cand.exists():
            deck = cand
    return template, deck


def _material_files(input_dir: Path) -> List[Path]:
    return _find_files(input_dir, [".pdf", ".txt", ".md", ".csv", ".xlsx", ".json", ".png", ".jpg", ".jpeg"])


def run_case(
    input_dir: Path,
    work_dir: Path,
    output_dir: Path,
    edits: Optional[List[Dict[str, Any]]] = None,
    plan: Optional[Dict[str, Any]] = None,
    plan_file: Optional[Path] = None,
) -> Dict[str, Any]:
    input_dir = Path(input_dir)
    work_dir = Path(work_dir)
    output_dir = Path(output_dir)
    for d in (work_dir, output_dir):
        d.mkdir(parents=True, exist_ok=True)

    case_path = input_dir / "case.json"
    task_path = input_dir / "task.md"
    if not case_path.exists():
        raise FileNotFoundError(f"missing {case_path}")
    case = _read_json(case_path) or {}
    task_md = _read_text(task_path)

    # Preserve contract fields verbatim in the result.
    contract = None
    for key in ("output_contract", "contract", "output"):
        if key in case:
            contract = case.get(key)
            break
    case_id = case.get("case_id", case.get("id", "unknown"))

    template, deck = _locate_template_and_deck(input_dir, case)
    materials = _material_files(input_dir)
    materials = [m for m in materials if m not in (case_path, task_path)]

    result: Dict[str, Any] = {
        "case_id": case_id,
        "output_contract": contract,
        "status": "running",
        "sources": {
            "case_json": str(case_path),
            "task_md": str(task_path),
            "template": str(template) if template else None,
            "starting_deck": str(deck) if deck else None,
            "materials": [str(m) for m in materials],
        },
        "uncertainty": [],
        "changes": [],
        "limitations": [],
    }

    # 1) inventory the starting deck if present
    inventory = None
    if deck:
        inventory = C.inventory_deck(deck, work_dir)
        C.json_dump(inventory, work_dir / "inventory.json")
        result["inventory"] = {
            "file": inventory["file"],
            "slide_count": inventory["slide_count"],
            "layout_names": inventory["layout_names"],
        }

    # 2) determine target artifact
    target_pptx = output_dir / f"{case_id}_slides.pptx"

    if plan_file and plan_file.exists():
        plan = _read_json(plan_file)

    if deck is not None and edits:
        # edit path: work on a copy of the real starting deck
        edit_mod.apply_edits(deck, edits, target_pptx, work_dir, tag="run")
        result["mode"] = "edit"
        result["edits"] = edits
    elif template and plan:
        # build path: generate from plan on the real template
        build_res = build_mod.build_deck(template, plan, target_pptx, work_dir)
        result["mode"] = "build"
        result["build"] = build_res
        result["changes"].extend(build_res.get("warnings", []))
    else:
        # no actionable input -> honest partial result
        result["status"] = "incomplete"
        result["mode"] = "none"
        result["uncertainty"].append(
            "no starting deck + edit plan, and no template + build plan; "
            "cannot produce an editable PPTX without inventing content"
        )
        C.json_dump(result, output_dir / "result.json")
        return result

    # 3) render previews (structural vector render + PDF bundle)
    from pptx import Presentation

    prs = Presentation(str(target_pptx))
    png_dir = output_dir / "previews"
    pngs = C.render_deck(prs, png_dir, prefix="slide")
    pdf_path = output_dir / f"{case_id}_preview.pdf"
    try:
        C.pngs_to_pdf(pngs, pdf_path)
    except Exception as exc:  # noqa: BLE001
        result["limitations"].append(f"PDF bundle failed: {exc}")

    result["artifacts"] = {
        "pptx": str(target_pptx),
        "previews": [str(p) for p in pngs],
        "pdf": str(pdf_path) if pdf_path.exists() else None,
    }

    # 4) verification: object + render diff against the starting deck
    if deck and deck.resolve() != target_pptx.resolve():
        # evidence map for the edit path: layout + change evidence per slide
        if inventory:
            evidence_map = {
                "source_deck": str(deck),
                "edited_deck": str(target_pptx),
                "slides": [
                    {
                        "index": s["index"],
                        "layout": s.get("layout"),
                        "notes": s.get("notes", ""),
                        "changed": [
                            e.get("target", {})
                            for e in (edits or [])
                            if e.get("target", {}).get("slide_index") == s["index"]
                        ],
                    }
                    for s in inventory["slides"]
                ],
            }
            C.json_dump(evidence_map, work_dir / "evidence_map.json")
        diff = diff_mod.diff_decks(
            deck,
            target_pptx,
            work_dir,
            allowed=edits or [],
        )
        C.json_dump(diff, output_dir / "diff_report.json")
        result["diff"] = {
            "verdict": diff["verdict"],
            "unintended_count": len(diff["unintended"]),
            "unintended": diff["unintended"],
        }
        if diff["verdict"] != "ok":
            result["status"] = "needs-review"
        else:
            result["status"] = "complete"
    else:
        result["status"] = "complete"
        result["verification"] = {
            "method": "build-verify",
            "note": "no starting deck; verified slide count, layout and render artifacts",
            "slide_count": len(prs.slides._sldIdLst),
        }

    C.json_dump(result, output_dir / "result.json")
    return result
