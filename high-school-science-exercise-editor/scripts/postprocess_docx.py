#!/usr/bin/env python3
"""Post-process generated DOCX files for Chinese high school teaching materials."""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path
from typing import Any

try:
    from docx import Document
    from docx.enum.table import WD_ALIGN_VERTICAL
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
except ImportError as exc:  # pragma: no cover - depends on local environment
    raise SystemExit(
        "Missing dependency: python-docx. Run 'python -m pip install -r requirements.txt' "
        "from the skill root."
    ) from exc

from create_reference_docx import (
    DEFAULT_CONFIG,
    configure_footer,
    configure_header,
    resolve_preset_config,
    set_rpr_fonts,
    set_snap_to_grid,
)

MATH_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
DRAWING_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
VML_NS = "urn:schemas-microsoft-com:vml"
LAYOUT_TABLE_MARKERS = ("answer-space", "option-grid", "side-by-side", "layout-borderless")
BORDER_EDGES = ("top", "left", "bottom", "right", "insideH", "insideV")


def iter_all_paragraphs(document: Document):
    """Yield every paragraph in body and nested table cells."""
    for paragraph in document.paragraphs:
        yield paragraph
    for table in document.tables:
        yield from iter_table_paragraphs(table)


def iter_table_paragraphs(table: Any):
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                yield paragraph
            for nested in cell.tables:
                yield from iter_table_paragraphs(nested)


def has_math_element(paragraph: Any) -> bool:
    p = paragraph._p
    return p.find(f".//{{{MATH_NS}}}oMath") is not None or p.find(f".//{{{MATH_NS}}}oMathPara") is not None


def has_image_element(paragraph: Any) -> bool:
    p = paragraph._p
    return p.find(f".//{{{DRAWING_NS}}}blip") is not None or p.find(f".//{{{VML_NS}}}imagedata") is not None


def get_effective_exact_spacing(paragraph: Any, styles: Any) -> str | None:
    """Return line spacing twips if paragraph or its style uses exact line spacing."""
    p_pr = paragraph._p.find(qn("w:pPr"))
    if p_pr is not None:
        spacing = p_pr.find(qn("w:spacing"))
        if spacing is not None:
            rule = spacing.get(qn("w:lineRule"))
            if rule == "exact":
                return spacing.get(qn("w:line"))
            if rule in ("atLeast", "auto"):
                return None

    style = getattr(paragraph, "style", None)
    visited: set[str] = set()
    while style is not None and style.name not in visited:
        visited.add(style.name)
        s_p_pr = style.element.find(qn("w:pPr"))
        if s_p_pr is not None:
            s_spacing = s_p_pr.find(qn("w:spacing"))
            if s_spacing is not None:
                rule = s_spacing.get(qn("w:lineRule"))
                if rule == "exact":
                    return s_spacing.get(qn("w:line"))
                if rule in ("atLeast", "auto"):
                    return None
        style = style.base_style
    return None


def protect_formula_spacing(document: Document) -> int:
    """Switch exact line spacing to atLeast and disable snapToGrid on paragraphs containing OMML."""
    fixed = 0
    for paragraph in iter_all_paragraphs(document):
        if not has_math_element(paragraph):
            continue
        p_pr = paragraph._p.get_or_add_pPr()
        exact_val = get_effective_exact_spacing(paragraph, document.styles)
        if exact_val is not None:
            spacing = p_pr.find(qn("w:spacing"))
            if spacing is None:
                spacing = OxmlElement("w:spacing")
                p_pr.append(spacing)
            spacing.set(qn("w:lineRule"), "atLeast")
            spacing.set(qn("w:line"), exact_val)
            fixed += 1
        set_snap_to_grid(p_pr, False)
    return fixed


def is_borderless_layout_table(table: Any) -> bool:
    """Detect intentional layout / answer-space tables that must keep borderless styling."""
    tbl_pr = table._tbl.find(qn("w:tblPr"))
    if tbl_pr is None:
        return False

    tbl_desc = tbl_pr.find(qn("w:tblDescription"))
    if tbl_desc is not None:
        val = (tbl_desc.get(qn("w:val")) or "").lower()
        if any(marker in val for marker in LAYOUT_TABLE_MARKERS):
            return True

    tbl_borders = tbl_pr.find(qn("w:tblBorders"))
    if tbl_borders is not None:
        edge_vals: list[str] = []
        for edge in ("top", "left", "bottom", "right"):
            el = tbl_borders.find(qn(f"w:{edge}"))
            if el is not None:
                edge_vals.append((el.get(qn("w:val")) or "").lower())
        if len(edge_vals) == 4 and all(v in ("none", "nil") for v in edge_vals):
            return True
    return False


def ensure_row_cant_split(row: Any) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    if tr_pr.find(qn("w:cantSplit")) is None:
        tr_pr.append(OxmlElement("w:cantSplit"))


def ensure_row_tbl_header(row: Any) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    if tr_pr.find(qn("w:tblHeader")) is None:
        tr_pr.append(OxmlElement("w:tblHeader"))


def set_table_borders(table: Any, border_eighths: int = 4) -> None:
    tbl_pr = table._tbl.tblPr
    tbl_borders = tbl_pr.find(qn("w:tblBorders"))
    if tbl_borders is None:
        tbl_borders = OxmlElement("w:tblBorders")
        tbl_pr.append(tbl_borders)
    for edge in BORDER_EDGES:
        el = tbl_borders.find(qn(f"w:{edge}"))
        if el is None:
            el = OxmlElement(f"w:{edge}")
            tbl_borders.append(el)
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), str(border_eighths))
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "000000")


def set_table_cell_margins(table: Any, top_bottom_twips: int = 60, left_right_twips: int = 100) -> None:
    tbl_pr = table._tbl.tblPr
    cell_mar = tbl_pr.find(qn("w:tblCellMar"))
    if cell_mar is None:
        cell_mar = OxmlElement("w:tblCellMar")
        tbl_pr.append(cell_mar)
    sides = {
        "top": top_bottom_twips,
        "bottom": top_bottom_twips,
        "left": left_right_twips,
        "right": left_right_twips,
    }
    for side, val in sides.items():
        el = cell_mar.find(qn(f"w:{side}"))
        if el is None:
            el = OxmlElement(f"w:{side}")
            cell_mar.append(el)
        el.set(qn("w:w"), str(val))
        el.set(qn("w:type"), "dxa")


def set_cell_bottom_border(cell: Any, border_eighths: int = 8) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_borders = tc_pr.find(qn("w:tcBorders"))
    if tc_borders is None:
        tc_borders = OxmlElement("w:tcBorders")
        tc_pr.append(tc_borders)
    bottom = tc_borders.find(qn("w:bottom"))
    if bottom is None:
        bottom = OxmlElement("w:bottom")
        tc_borders.append(bottom)
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(border_eighths))
    bottom.set(qn("w:space"), "0")
    bottom.set(qn("w:color"), "000000")


def normalize_cell_runs(cell: Any, fonts: dict[str, str], *, center: bool = False, bold: bool = False) -> None:
    for paragraph in cell.paragraphs:
        if center:
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_pr = paragraph._p.get_or_add_pPr()
        set_snap_to_grid(p_pr, False)
        for run in paragraph.runs:
            if bold:
                run.bold = True
            r_pr = run._r.get_or_add_rPr()
            r_fonts = r_pr.find(qn("w:rFonts"))
            if r_fonts is None or not r_fonts.get(qn("w:eastAsia")):
                set_rpr_fonts(r_pr, fonts["latin_body"], fonts["chinese_body"])


def refine_tables(document: Document, config: dict[str, Any]) -> tuple[int, int]:
    """Apply crisp borders & header repeat to data tables while preserving borderless layout tables."""
    table_cfg = config.get("table", {})
    fonts = config["fonts"]
    border_eighths = max(2, int(round(float(table_cfg.get("border_pt", 0.5)) * 8)))
    header_eighths = max(border_eighths, int(round(float(table_cfg.get("header_bottom_border_pt", 1.0)) * 8)))
    tb_twips = int(round(float(table_cfg.get("cell_margin_top_bottom_pt", 3)) * 20))
    lr_twips = int(round(float(table_cfg.get("cell_margin_left_right_pt", 5)) * 20))
    repeat_header = bool(table_cfg.get("repeat_header", True))
    cant_split = bool(table_cfg.get("cant_split_rows", True))

    data_tables = 0
    layout_tables = 0

    for table in document.tables:
        if is_borderless_layout_table(table):
            layout_tables += 1
            if cant_split:
                for row in table.rows:
                    ensure_row_cant_split(row)
            continue

        data_tables += 1
        set_table_borders(table, border_eighths=border_eighths)
        set_table_cell_margins(table, top_bottom_twips=tb_twips, left_right_twips=lr_twips)

        rows = table.rows
        if not rows:
            continue

        first_cell_text = rows[0].cells[0].text.strip() if rows[0].cells else ""
        is_compact_answer_table = first_cell_text in ("题号", "题 号") and len(rows[0].cells) >= 3

        for idx, row in enumerate(rows):
            if cant_split:
                ensure_row_cant_split(row)
            if idx == 0 and repeat_header and len(rows) > 1:
                ensure_row_tbl_header(row)
            for cell in row.cells:
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                if idx == 0:
                    set_cell_bottom_border(cell, border_eighths=header_eighths)
                normalize_cell_runs(
                    cell,
                    fonts,
                    center=is_compact_answer_table,
                    bold=(idx == 0 and is_compact_answer_table),
                )
    return data_tables, layout_tables


def ensure_keep_next(paragraph: Any) -> bool:
    p_pr = paragraph._p.get_or_add_pPr()
    if p_pr.find(qn("w:keepNext")) is None:
        p_pr.append(OxmlElement("w:keepNext"))
        return True
    return False


def enforce_keep_with_next(document: Document) -> int:
    """Keep headings, figures + captions, and table captions paired with following content."""
    updated = 0
    paragraphs = list(document.paragraphs)
    heading_styles = {
        "Heading 1",
        "Heading 2",
        "Heading 3",
        "Heading 4",
        "Question Group",
        "Section Banner",
        "Knowledge Label",
    }

    for idx, paragraph in enumerate(paragraphs):
        style_name = paragraph.style.name if paragraph.style else ""
        text = paragraph.text.strip()
        if style_name in heading_styles and text:
            if ensure_keep_next(paragraph):
                updated += 1

        if style_name == "Table Caption" or re.match(r"^表\s*\d+\b", text):
            if ensure_keep_next(paragraph):
                updated += 1

        if has_image_element(paragraph) and idx + 1 < len(paragraphs):
            next_p = paragraphs[idx + 1]
            next_style = next_p.style.name if next_p.style else ""
            next_text = next_p.text.strip()
            if next_style in ("Caption", "Image Caption") or re.match(r"^图\s*\d+\b", next_text):
                if paragraph.alignment is None:
                    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                if ensure_keep_next(paragraph):
                    updated += 1

    # Also ensure paragraphs inside tables keep image + caption paired.
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                c_paras = list(cell.paragraphs)
                for idx, paragraph in enumerate(c_paras):
                    if has_image_element(paragraph) and idx + 1 < len(c_paras):
                        next_text = c_paras[idx + 1].text.strip()
                        if re.match(r"^图\s*\d+\b", next_text):
                            if ensure_keep_next(paragraph):
                                updated += 1
    return updated


def sanitize_student_metadata(document: Document) -> int:
    """Scrub internal teacher/answer strings from student DOCX core properties."""
    cleared = 0
    props = document.core_properties
    leak_pattern = re.compile(r"教师|答案|解析|参考|评分")
    for attr in ("comments", "keywords", "subject"):
        value = getattr(props, attr, "") or ""
        if leak_pattern.search(value):
            setattr(props, attr, "")
            cleared += 1
    return cleared


def postprocess_docx(
    docx_path: Path,
    *,
    config_path: Path = DEFAULT_CONFIG,
    preset: str | None = None,
    header_text: str | None = None,
    footer_prefix: str | None = None,
    profile_label: str | None = None,
    sanitize_student: bool = False,
    output_path: Path | None = None,
) -> dict[str, int]:
    """Post-process an existing DOCX and return change statistics."""
    raw_config = json.loads(config_path.read_text(encoding="utf-8-sig"))
    config, _ = resolve_preset_config(raw_config, preset)
    fonts = config["fonts"]
    header_size = float(config.get("styles", {}).get("header_footer", {}).get("size_pt", 9))

    document = Document(str(docx_path))
    formula_paragraphs_fixed = protect_formula_spacing(document)
    data_tables_styled, layout_tables_preserved = refine_tables(document, config)
    keep_next_added = enforce_keep_with_next(document)
    metadata_scrubbed = sanitize_student_metadata(document) if sanitize_student else 0

    if header_text is not None or profile_label is not None:
        effective_header = "" if header_text is None else header_text
        for section in document.sections:
            configure_header(
                section.header.paragraphs[0],
                fonts,
                header_size,
                effective_header,
                profile_label=profile_label,
            )
    if footer_prefix is not None:
        for section in document.sections:
            configure_footer(
                section.footer.paragraphs[0],
                fonts,
                header_size,
                prefix=footer_prefix,
            )

    target = output_path or docx_path
    target.parent.mkdir(parents=True, exist_ok=True)
    document.save(str(target))
    return {
        "formula_paragraphs_fixed": formula_paragraphs_fixed,
        "data_tables_styled": data_tables_styled,
        "layout_tables_preserved": layout_tables_preserved,
        "keep_next_added": keep_next_added,
        "metadata_scrubbed": metadata_scrubbed,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("docx", type=Path, help="Input DOCX file to post-process")
    parser.add_argument("--output", type=Path, default=None, help="Output DOCX path (defaults to in-place update)")
    parser.add_argument("--config", type=Path, default=DEFAULT_CONFIG)
    parser.add_argument(
        "--preset",
        choices=["handout", "handout_loose", "worksheet", "exam_a4", "exam_a3"],
        default=None,
    )
    parser.add_argument("--header-text", default=None, help="Optional header text override")
    parser.add_argument("--footer-prefix", default=None, help="Optional footer prefix override")
    parser.add_argument("--profile-label", choices=["学生版", "教师版"], default=None)
    parser.add_argument("--sanitize-student", action="store_true", help="Scrub teacher/answer hints in core properties")
    args = parser.parse_args()

    stats = postprocess_docx(
        args.docx.resolve(),
        config_path=args.config.resolve(),
        preset=args.preset,
        header_text=args.header_text,
        footer_prefix=args.footer_prefix,
        profile_label=args.profile_label,
        sanitize_student=args.sanitize_student,
        output_path=args.output.resolve() if args.output else None,
    )
    print(json.dumps(stats, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
