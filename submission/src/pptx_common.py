"""Shared helpers for the academic slide build/edit skill.

All functions are side-effect free or operate only on the objects handed to
them.  This module is intentionally dependency-light: python-pptx, Pillow and
numpy are the only hard requirements beyond the standard library.
"""

from __future__ import annotations

import hashlib
import io
import json
import os
import re
import sys
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Tuple

try:
    import numpy as np
except Exception:  # pragma: no cover - numpy is listed in requirements.txt
    np = None

try:
    from PIL import Image
except Exception:  # pragma: no cover - Pillow is listed in requirements.txt
    Image = None

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Emu

# ---------------------------------------------------------------------------
# constants
# ---------------------------------------------------------------------------

EMU_PER_INCH = 914400
PNG_DPI = 110

CHART_TYPE_NAMES: Dict[Any, str] = {}
for _name in dir(XL_CHART_TYPE):
    if _name.endswith("_") or _name.startswith("_"):
        continue
    _val = getattr(XL_CHART_TYPE, _name)
    if isinstance(_val, XL_CHART_TYPE):
        CHART_TYPE_NAMES[_val] = _name


# ---------------------------------------------------------------------------
# generic helpers
# ---------------------------------------------------------------------------


def json_dump(obj: Any, path: Path) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(
        json.dumps(obj, ensure_ascii=False, indent=2, default=_json_default),
        encoding="utf-8",
    )
    return path


def json_load(path: Path) -> Any:
    with open(path, "r", encoding="utf-8") as fh:
        return json.load(fh)


def _json_default(obj: Any) -> Any:
    if isinstance(obj, Path):
        return str(obj)
    if isinstance(obj, Emu):
        return int(obj)
    return str(obj)


def norm_text(text: str) -> str:
    """Whitespace-normalised text used for matching and diffing."""
    return re.sub(r"\s+", " ", text or "").strip()


def sha256_hex(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def sha256_file(path: Path) -> str:
    return sha256_hex(path.read_bytes())


def avg_hash(image: "Image.Image", size: int = 8) -> str:
    """Average hash of a grayscale thumbnail; used for render-level diff."""
    if Image is None or np is None:
        return "no-pil"
    try:
        g = image.convert("L").resize((size, size))
        arr = np.asarray(g, dtype=float)
        mean = arr.mean()
        bits = (arr > mean).flatten()
        return "".join("1" if b else "0" for b in bits)
    except Exception:
        return "err"


def picture_blob_hash(shape: Any) -> Optional[str]:
    """Hash of an embedded picture's raw bytes (robust against re-encoding)."""
    try:
        if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
            return sha256_hex(shape.image.blob)
    except Exception:
        pass
    return None


def _cell_text(cell: Any) -> str:
    try:
        return norm_text(cell.text_frame.text)
    except Exception:
        return ""


def _table_data(shape: Any) -> Dict[str, Any]:
    tbl = shape.table
    rows = []
    try:
        for row in tbl.rows:
            rows.append([_cell_text(c) for c in row.cells])
    except Exception:
        pass
    return {"rows": rows, "nrows": len(tbl.rows), "ncols": len(tbl.columns)}


def _chart_data(chart: Any) -> Dict[str, Any]:
    """Serialize the cached data of a pptx Chart object."""
    try:
        chart_type = CHART_TYPE_NAMES.get(chart.chart_type, str(chart.chart_type))
    except Exception:
        chart_type = "unknown"
    series = []
    try:
        for s in chart.plots[0].series:
            series.append(
                {
                    "name": norm_text(s.name) if s.name is not None else None,
                    "values": list(s.values),
                }
            )
    except Exception:
        pass
    try:
        categories = [norm_text(c) for c in chart.plots[0].categories]
    except Exception:
        categories = []
    return {
        "chart_type": chart_type,
        "series": series,
        "categories": categories,
    }


# ---------------------------------------------------------------------------
# slide / shape inventory
# ---------------------------------------------------------------------------


def paragraph_runs(paragraph: Any) -> List[Dict[str, Any]]:
    runs = []
    for run in paragraph.runs:
        runs.append(
            {
                "text": run.text,
                "bold": run.font.bold,
                "italic": run.font.italic,
                "size": run.font.size.pt if run.font.size is not None else None,
                "name": run.font.name,
                "color": (
                    str(run.font.color.rgb)
                    if run.font.color is not None and run.font.color.type is not None
                    else None
                ),
            }
        )
    return runs


def shape_record(shape: Any, slide_index: int) -> Dict[str, Any]:
    rec: Dict[str, Any] = {
        "slide_index": slide_index,
        "shape_id": getattr(shape, "shape_id", None),
        "shape_name": shape.name,
        "shape_type": str(shape.shape_type),
        "left": int(shape.left) if shape.left is not None else None,
        "top": int(shape.top) if shape.top is not None else None,
        "width": int(shape.width) if shape.width is not None else None,
        "height": int(shape.height) if shape.height is not None else None,
        "rotation": getattr(shape, "rotation", 0.0),
    }
    if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
        rec["children"] = [
            shape_record(child, slide_index) for child in shape.shapes
        ]
    if getattr(shape, "has_text_frame", False):
        paragraphs = []
        for p in shape.text_frame.paragraphs:
            paragraphs.append(
                {"text": p.text, "runs": paragraph_runs(p), "level": p.level}
            )
        rec["text"] = shape.text_frame.text
        rec["paragraphs"] = paragraphs
    if getattr(shape, "has_table", False):
        rec["table"] = _table_data(shape)
    if getattr(shape, "has_chart", False):
        rec["chart"] = _chart_data(shape.chart)
    pic_hash = picture_blob_hash(shape)
    if pic_hash:
        rec["picture_sha256"] = pic_hash
    return rec


def _slide_id(slide: Any) -> str:
    try:
        return str(slide.slide_id)
    except Exception:
        return "unknown"


def slide_layout_name(slide: Any) -> Optional[str]:
    try:
        return slide.slide_layout.name
    except Exception:
        return None


def slide_notes(slide: Any) -> str:
    try:
        if slide.has_notes_slide:
            return slide.notes_slide.notes_text_frame.text
    except Exception:
        pass
    return ""


def inventory_deck(path: Path, workdir: Optional[Path] = None) -> Dict[str, Any]:
    """Read-only structural inventory of a deck.

    Returns slide geometry, layout lineage, per-shape records, chart data,
    notes, and a compact fingerprint used later for object-level diffing.
    """
    workdir = workdir or path.parent
    prs = Presentation(str(path))
    slides = []
    for idx, slide in enumerate(prs.slides):
        shapes = [shape_record(sh, idx) for sh in slide.shapes]
        slides.append(
            {
                "index": idx,
                "slide_id": _slide_id(slide),
                "layout": slide_layout_name(slide),
                "num_shapes": len(slide.shapes),
                "shapes": shapes,
                "notes": slide_notes(slide),
            }
        )
    fingerprints = {
        f"slide_{i}": fingerprint_of_slide(s["shapes"]) for i, s in enumerate(slides)
    }
    deck = {
        "file": str(path),
        "slide_width": int(prs.slide_width),
        "slide_height": int(prs.slide_height),
        "slide_count": len(slides),
        "layout_names": sorted(
            {s["layout"] for s in slides if s.get("layout")}
        ),
        "slides": slides,
        "fingerprints": fingerprints,
    }
    return deck


def fingerprint_of_slide(shapes: List[Dict[str, Any]]) -> str:
    """Compact, order-insensitive object fingerprint for one slide."""
    parts = []
    for sh in shapes:
        parts.append(
            "|".join(
                [
                    str(sh.get("shape_id")),
                    str(sh.get("shape_name")),
                    str(sh.get("shape_type")),
                    norm_text(sh.get("text", "")),
                    str(sh.get("left")),
                    str(sh.get("top")),
                    str(sh.get("width")),
                    str(sh.get("height")),
                    json.dumps(sh.get("chart"), sort_keys=True, default=str)
                    if sh.get("chart")
                    else "",
                    str(sh.get("picture_sha256") or ""),
                    json.dumps(sh.get("table"), sort_keys=True, default=str)
                    if sh.get("table")
                    else "",
                ]
            )
        )
    return sha256_hex("\n".join(sorted(parts)).encode("utf-8"))


# ---------------------------------------------------------------------------
# chart data editing helpers
# ---------------------------------------------------------------------------

def parse_chart_data(spec: Dict[str, Any]) -> Dict[str, Any]:
    """Build chart-data objects from a JSON spec.

    Returns {"data": CategoryChartData, "categories": [...], "series": [...]}.
    Spec shape: {"categories": [...], "series": [{"name": str, "values": [...]}]}
    """
    categories = [str(c) for c in spec.get("categories", [])]
    series_specs = spec.get("series", [])
    if not categories:
        raise ValueError("chart data spec requires non-empty 'categories'")
    if not series_specs:
        raise ValueError("chart data spec requires non-empty 'series'")
    data = CategoryChartData()
    data.categories = categories
    series = []
    for s in series_specs:
        vals = list(s.get("values", []))
        if len(vals) != len(categories):
            raise ValueError(
                f"series '{s.get('name')}' has {len(vals)} values but "
                f"{len(categories)} categories"
            )
        name = str(s.get("name", ""))
        data.add_series(name, vals)
        series.append({"name": name, "values": vals})
    return {"data": data, "categories": categories, "series": series}


def replace_chart_data(chart: Any, spec: Dict[str, Any]) -> Dict[str, Any]:
    """Replace the cached data of an existing chart, keeping its type/style.

    Chart XML keeps the plot-area formatting; `replace_data` only swaps the
    embedded cached workbook values and series/category references.  The
    number of categories and series must match the original chart; this is
    validated before any mutation.
    """
    chart_type = CHART_TYPE_NAMES.get(chart.chart_type, str(chart.chart_type))
    before = _chart_data(chart)
    parsed = parse_chart_data(spec)
    n_old_cat = len(before.get("categories", []))
    n_new_cat = len(parsed["categories"])
    n_old_ser = len(before.get("series", []))
    n_new_ser = len(parsed["series"])
    if n_new_cat != n_old_cat or n_new_ser != n_old_ser:
        raise ValueError(
            "chart data dimensions must match original: "
            f"categories {n_old_cat}->{n_new_cat}, series {n_old_ser}->{n_new_ser}"
        )
    chart.replace_data(parsed["data"])
    return {
        "chart_type": chart_type,
        "before": before,
        "after": _chart_data(chart),
    }


# ---------------------------------------------------------------------------
# slide rendering (pure-python vector approximation)
# ---------------------------------------------------------------------------

def _shape_bbox(shape: Any, slide_w: int, slide_h: int) -> Tuple[float, float, float, float]:
    l = (shape.left or 0) / EMU_PER_INCH
    t = (shape.top or 0) / EMU_PER_INCH
    w = (shape.width or 0) / EMU_PER_INCH
    h = (shape.height or 0) / EMU_PER_INCH
    sw = slide_w / EMU_PER_INCH
    sh_ = slide_h / EMU_PER_INCH
    # matplotlib axes use data coordinates; place origin at top-left and invert
    return (l / sw, 1 - (t + h) / sh_, w / sw, h / sh_)


_CJK_FONT_CANDIDATES = [
    "Microsoft YaHei",
    "SimHei",
    "Noto Sans CJK SC",
    "Noto Sans CJK JP",
    "Noto Sans SC",
    "Source Han Sans SC",
    "WenQuanYi Zen Hei",
    "PingFang SC",
    "Arial Unicode MS",
    "SimSun",
]


def _configure_cjk_font(font_manager: Any) -> None:
    """Register a system CJK font if one is present (best-effort)."""
    import matplotlib

    available = {f.name for f in font_manager.fontManager.ttflist}
    for name in _CJK_FONT_CANDIDATES:
        if name in available:
            matplotlib.rcParams["font.sans-serif"] = [name] + list(
                matplotlib.rcParams.get("font.sans-serif", [])
            )
            matplotlib.rcParams["axes.unicode_minus"] = False
            return


def _draw_text(ax: Any, text: str, bbox: Tuple[float, float, float, float]) -> None:
    x, y, w, h = bbox
    if not text:
        return
    ax.text(
        x + w / 2,
        y + h / 2,
        text,
        ha="center",
        va="center",
        wrap=True,
        fontsize=8,
        color="#1a1a1a",
    )


def render_slide_png(prs: Any, slide: Any, out: Path, dpi: int = PNG_DPI) -> Path:
    """Render one slide to PNG using matplotlib primitives.

    This is a structural preview (position/size/text/image fidelity), not a
    pixel-perfect Office render.  Prefer LibreOffice conversion when available;
    the skill records which renderer produced each artifact.
    """
    import matplotlib
    matplotlib.use("Agg")
    import warnings

    import matplotlib.pyplot as plt
    from matplotlib import font_manager

    # Best-effort CJK-capable font so previews keep readable text; when no
    # such font is installed we fall back to the default and note the limit.
    try:
        _configure_cjk_font(font_manager)
    except Exception:
        pass
    warnings.filterwarnings(
        "ignore", message="Glyph .* missing from font"
    )

    sw_in = prs.slide_width / EMU_PER_INCH
    sh_in = prs.slide_height / EMU_PER_INCH
    fig = plt.figure(figsize=(sw_in, sh_in), dpi=dpi)
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set_xlim(0, 1)
    ax.set_ylim(0, 1)
    ax.axis("off")
    ax.set_facecolor("white")

    for shape in slide.shapes:
        try:
            bbox = _shape_bbox(shape, prs.slide_width, prs.slide_height)
        except Exception:
            continue
        st = shape.shape_type
        if getattr(shape, "has_text_frame", False) and shape.text_frame.text.strip():
            _draw_text(ax, shape.text_frame.text, bbox)
        elif st == MSO_SHAPE_TYPE.PICTURE:
            try:
                img = Image.open(io.BytesIO(shape.image.blob))
                ax.imshow(img, extent=[bbox[0], bbox[0] + bbox[2], bbox[1], bbox[1] + bbox[3]], aspect="auto")
            except Exception:
                ax.add_patch(
                    __import__("matplotlib").patches.Rectangle(
                        (bbox[0], bbox[1]), bbox[2], bbox[3], fill=False, edgecolor="gray"
                    )
                )
        elif getattr(shape, "has_chart", False):
            ax.text(
                bbox[0] + bbox[2] / 2,
                bbox[1] + bbox[3] / 2,
                f"[chart: {CHART_TYPE_NAMES.get(shape.chart.chart_type, '?')}]",
                ha="center",
                va="center",
                fontsize=8,
                color="#555555",
                style="italic",
            )
        elif getattr(shape, "has_table", False):
            _draw_text(ax, "[table]", bbox)

    out.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(out, dpi=dpi, facecolor="white", bbox_inches="tight", pad_inches=0)
    plt.close(fig)
    return out


def render_deck(prs: Any, outdir: Path, prefix: str = "slide") -> List[Path]:
    """Render every slide to PNG; returns the list of written files."""
    paths = []
    for i, slide in enumerate(prs.slides):
        p = outdir / f"{prefix}_{i + 1:02d}.png"
        render_slide_png(prs, slide, p)
        paths.append(p)
    return paths


def pngs_to_pdf(pngs: List[Path], out: Path) -> Path:
    """Concatenate slide PNGs into a single PDF via PIL."""
    if Image is None:
        raise RuntimeError("Pillow required to write PDF previews")
    images = [Image.open(p).convert("RGB") for p in pngs]
    out.parent.mkdir(parents=True, exist_ok=True)
    images[0].save(out, "PDF", save_all=True, append_images=images[1:])
    return out


# ---------------------------------------------------------------------------
# misc
# ---------------------------------------------------------------------------

def ensure_dir(path: Path) -> Path:
    path.mkdir(parents=True, exist_ok=True)
    return path
