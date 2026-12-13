#!/usr/bin/env python3
"""Command-line entry points for the academic-slide skill.

Usage (all paths absolute, or relative to --workdir):

  python runner.py inventory --deck in.pptx --out inventory.json
  python runner.py build --template t.pptx --plan plan.json --out out.pptx
  python runner.py edit --deck in.pptx --edits edits.json --out out.pptx
  python runner.py chart --deck in.pptx --edits edits.json --out out.pptx
  python runner.py diff --before a.pptx --after b.pptx --allowed edits.json
  python runner.py render --deck in.pptx --outdir previews
  python runner.py run --input /input --work /app/work --output /app/output \
                        [--plan plan.json] [--edits edits.json]
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional

from . import pptx_common as C
from . import pptx_build as build_mod
from . import pptx_diff as diff_mod
from . import pptx_edit as edit_mod
from . import pptx_run as run_mod


def _p(value: str, workdir: Path) -> Path:
    p = Path(value)
    if not p.is_absolute():
        p = workdir / p
    return p


def _load_json(path: Optional[str], workdir: Path) -> Any:
    if not path:
        return None
    p = _p(path, workdir)
    return C.json_load(p)


def cmd_inventory(args: argparse.Namespace) -> int:
    inv = C.inventory_deck(_p(args.deck, args.workdir), args.workdir)
    C.json_dump(inv, _p(args.out, args.workdir))
    print(json.dumps({"slide_count": inv["slide_count"], "out": args.out}))
    return 0


def cmd_build(args: argparse.Namespace) -> int:
    plan = _load_json(args.plan, args.workdir)
    if plan is None:
        print("error: --plan required", file=sys.stderr)
        return 2
    res = build_mod.build_deck(
        _p(args.template, args.workdir), plan, _p(args.out, args.workdir), args.workdir
    )
    C.json_dump(res, args.workdir / "build_report.json")
    print(json.dumps({"slide_count": res["slide_count"], "warnings": res["warnings"]}))
    return 0


def cmd_edit(args: argparse.Namespace) -> int:
    edits = _load_json(args.edits, args.workdir)
    if not isinstance(edits, list):
        print("error: --edits must be a JSON array", file=sys.stderr)
        return 2
    res = edit_mod.apply_edits(
        _p(args.deck, args.workdir),
        edits,
        _p(args.out, args.workdir),
        args.workdir,
        tag=args.tag,
    )
    C.json_dump(res, args.workdir / "edit_report.json")
    print(json.dumps({"applied": res["applied"], "failed": res["failed"]}))
    return 0


def cmd_chart(args: argparse.Namespace) -> int:
    # chart replacement is just the edit action 'replace_chart_data'
    return cmd_edit(args)


def cmd_diff(args: argparse.Namespace) -> int:
    allowed = _load_json(args.allowed, args.workdir)
    res = diff_mod.diff_decks(
        _p(args.before, args.workdir),
        _p(args.after, args.workdir),
        args.workdir,
        allowed=allowed if isinstance(allowed, list) else None,
    )
    C.json_dump(res, args.workdir / "diff_report.json")
    print(json.dumps({"verdict": res["verdict"], "unintended": len(res["unintended"])}))
    return 0


def cmd_render(args: argparse.Namespace) -> int:
    from pptx import Presentation

    prs = Presentation(str(_p(args.deck, args.workdir)))
    outdir = _p(args.outdir, args.workdir)
    pngs = C.render_deck(prs, outdir, prefix=args.prefix)
    pdf = outdir / "preview.pdf"
    try:
        C.pngs_to_pdf(pngs, pdf)
    except Exception as exc:  # noqa: BLE001
        print(f"pdf bundle failed: {exc}", file=sys.stderr)
    print(json.dumps({"pngs": [str(p) for p in pngs], "pdf": str(pdf)}))
    return 0


def cmd_run(args: argparse.Namespace) -> int:
    res = run_mod.run_case(
        _p(args.input, args.workdir),
        _p(args.work, args.workdir),
        _p(args.output, args.workdir),
        edits=_load_json(args.edits, args.workdir),
        plan=_load_json(args.plan, args.workdir),
        plan_file=_p(args.plan, args.workdir) if args.plan else None,
    )
    print(json.dumps({"status": res["status"], "case_id": res["case_id"]}))
    return 0


def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--workdir", type=str, default=str(Path.cwd()))
    sub = parser.add_subparsers(dest="cmd", required=True)

    p = sub.add_parser("inventory")
    p.add_argument("--deck", required=True)
    p.add_argument("--out", default="inventory.json")
    p.set_defaults(func=cmd_inventory)

    p = sub.add_parser("build")
    p.add_argument("--template", required=True)
    p.add_argument("--plan", required=True)
    p.add_argument("--out", required=True)
    p.set_defaults(func=cmd_build)

    p = sub.add_parser("edit")
    p.add_argument("--deck", required=True)
    p.add_argument("--edits", required=True)
    p.add_argument("--out", required=True)
    p.add_argument("--tag", default="edit")
    p.set_defaults(func=cmd_edit)

    p = sub.add_parser("chart")
    p.add_argument("--deck", required=True)
    p.add_argument("--edits", required=True)
    p.add_argument("--out", required=True)
    p.add_argument("--tag", default="chart")
    p.set_defaults(func=cmd_chart)

    p = sub.add_parser("diff")
    p.add_argument("--before", required=True)
    p.add_argument("--after", required=True)
    p.add_argument("--allowed")
    p.set_defaults(func=cmd_diff)

    p = sub.add_parser("render")
    p.add_argument("--deck", required=True)
    p.add_argument("--outdir", default="previews")
    p.add_argument("--prefix", default="slide")
    p.set_defaults(func=cmd_render)

    p = sub.add_parser("run")
    p.add_argument("--input", required=True)
    p.add_argument("--work", required=True)
    p.add_argument("--output", required=True)
    p.add_argument("--plan")
    p.add_argument("--edits")
    p.set_defaults(func=cmd_run)

    args = parser.parse_args(argv)
    args.workdir = Path(args.workdir)
    return args.func(args)


if __name__ == "__main__":
    raise SystemExit(main())
