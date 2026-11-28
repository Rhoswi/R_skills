#!/usr/bin/env python3
"""Create a portable DOCX style reference from assets/style-tokens.json."""

from __future__ import annotations

import argparse
import copy
import json
import sys
from pathlib import Path
from typing import Any

try:
    from docx import Document
    from docx.enum.section import WD_ORIENT
    from docx.enum.style import WD_STYLE_TYPE
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Mm, Pt
except ImportError as exc:  # pragma: no cover - depends on local environment
    raise SystemExit(
        "Missing dependency: python-docx. Run 'python -m pip install -r requirements.txt' "
        "from the skill root."
    ) from exc

SKILL_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_CONFIG = SKILL_ROOT / "assets" / "style-tokens.json"
MM_TO_TWIPS = 56.6929133858


def deep_merge(base: dict[str, Any], override: dict[str, Any]) -> dict[str, Any]:
    """Return a deep copy of base merged with override."""
    result = copy.deepcopy(base)
    for key, value in override.items():
        if isinstance(value, dict) and isinstance(result.get(key), dict):
            result[key] = deep_merge(result[key], value)
        else:
            result[key] = copy.deepcopy(value)
    return result


def resolve_preset_config(config: dict[str, Any], preset: str | None) -> tuple[dict[str, Any], str | None]:
    """Merge selected preset overrides onto base config while preserving legacy configs."""
    resolved = copy.deepcopy(config)
    presets = resolved.get("presets")
    if not isinstance(presets, dict) or not presets:
        return resolved, None

    chosen = preset or resolved.get("default_preset") or next(iter(presets))
    if chosen not in presets:
        available = ", ".join(sorted(presets.keys()))
        raise ValueError(f"Unknown preset '{chosen}'. Available presets: {available}")

    preset_spec = presets[chosen]
    if isinstance(preset_spec.get("page"), dict):
        resolved.setdefault("document", {})["page"] = deep_merge(
            resolved.get("document", {}).get("page", {}),
            preset_spec["page"],
        )
    if isinstance(preset_spec.get("styles"), dict):
        resolved["styles"] = deep_merge(resolved.get("styles", {}), preset_spec["styles"])
    return resolved, chosen


def set_rpr_fonts(r_pr: Any, latin: str, east_asia: str, *, size_pt: float | None = None) -> None:
    """Apply complete ASCII/hAnsi/eastAsia/cs font settings to a w:rPr element."""
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)
    r_fonts.set(qn("w:ascii"), latin)
    r_fonts.set(qn("w:hAnsi"), latin)
    r_fonts.set(qn("w:eastAsia"), east_asia)
    r_fonts.set(qn("w:cs"), latin)
    r_fonts.set(qn("w:hint"), "eastAsia")

    if size_pt is not None:
        half_points = str(int(round(size_pt * 2)))
        for tag in ("w:sz", "w:szCs"):
            sz = r_pr.find(qn(tag))
            if sz is None:
                sz = OxmlElement(tag)
                r_pr.append(sz)
            sz.set(qn("w:val"), half_points)


def set_run_fonts(style: Any, latin: str, east_asia: str) -> None:
    """Configure font family attributes on a style."""
    style.font.name = latin
    r_pr = style.element.get_or_add_rPr()
    set_rpr_fonts(r_pr, latin, east_asia)


def configure_doc_defaults(document: Document, fonts: dict[str, str], body_spec: dict[str, Any]) -> None:
    """Set styles.xml docDefaults so unstyled/Pandoc runs never fall back to Calibri."""
    styles_el = document.styles.element
    doc_defaults = styles_el.find(qn("w:docDefaults"))
    if doc_defaults is None:
        doc_defaults = OxmlElement("w:docDefaults")
        styles_el.insert(0, doc_defaults)

    r_pr_default = doc_defaults.find(qn("w:rPrDefault"))
    if r_pr_default is None:
        r_pr_default = OxmlElement("w:rPrDefault")
        doc_defaults.append(r_pr_default)
    r_pr = r_pr_default.find(qn("w:rPr"))
    if r_pr is None:
        r_pr = OxmlElement("w:rPr")
        r_pr_default.append(r_pr)
    set_rpr_fonts(
        r_pr,
        fonts["latin_body"],
        fonts["chinese_body"],
        size_pt=float(body_spec.get("size_pt", 10.5)),
    )

    p_pr_default = doc_defaults.find(qn("w:pPrDefault"))
    if p_pr_default is None:
        p_pr_default = OxmlElement("w:pPrDefault")
        doc_defaults.append(p_pr_default)
    p_pr = p_pr_default.find(qn("w:pPr"))
    if p_pr is None:
        p_pr = OxmlElement("w:pPr")
        p_pr_default.append(p_pr)
    if body_spec.get("snap_to_grid") is False:
        set_snap_to_grid(p_pr, False)


def set_snap_to_grid(p_pr: Any, enabled: bool) -> None:
    """Write <w:snapToGrid w:val="0|1"/> onto a paragraph/style w:pPr element."""
    snap = p_pr.find(qn("w:snapToGrid"))
    if snap is None:
        snap = OxmlElement("w:snapToGrid")
        p_pr.append(snap)
    snap.set(qn("w:val"), "1" if enabled else "0")


def add_bottom_border(paragraph: Any, *, sz_eighths: int = 4, color: str = "666666") -> None:
    """Add a subtle bottom rule to a paragraph (used for headers)."""
    p_pr = paragraph._p.get_or_add_pPr()
    p_bdr = p_pr.find(qn("w:pBdr"))
    if p_bdr is None:
        p_bdr = OxmlElement("w:pBdr")
        p_pr.append(p_bdr)
    bottom = p_bdr.find(qn("w:bottom"))
    if bottom is None:
        bottom = OxmlElement("w:bottom")
        p_bdr.append(bottom)
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(sz_eighths))
    bottom.set(qn("w:space"), "2")
    bottom.set(qn("w:color"), color)


def clear_paragraph(paragraph: Any) -> None:
    """Remove all child runs/fields from a paragraph while keeping pPr if desired."""
    for child in list(paragraph._p):
        if child.tag != qn("w:pPr"):
            paragraph._p.remove(child)


def add_styled_text_run(
    paragraph: Any,
    text: str,
    fonts: dict[str, str],
    size_pt: float,
) -> Any:
    """Append a run with explicit Chinese/Latin font and size."""
    run = paragraph.add_run(text)
    run.font.name = fonts["latin_body"]
    run.font.size = Pt(size_pt)
    set_rpr_fonts(run._r.get_or_add_rPr(), fonts["latin_body"], fonts["chinese_body"], size_pt=size_pt)
    return run


def append_field(
    paragraph: Any,
    field_name: str,
    default_text: str,
    fonts: dict[str, str],
    size_pt: float,
) -> None:
    """Append a valid multi-run Word field (begin / instrText / separate / text / end)."""
    begin_run = paragraph.add_run()
    set_rpr_fonts(begin_run._r.get_or_add_rPr(), fonts["latin_body"], fonts["chinese_body"], size_pt=size_pt)
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    begin_run._r.append(fld_begin)

    instr_run = paragraph.add_run()
    set_rpr_fonts(instr_run._r.get_or_add_rPr(), fonts["latin_body"], fonts["chinese_body"], size_pt=size_pt)
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" {field_name} "
    instr_run._r.append(instr)

    sep_run = paragraph.add_run()
    set_rpr_fonts(sep_run._r.get_or_add_rPr(), fonts["latin_body"], fonts["chinese_body"], size_pt=size_pt)
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    sep_run._r.append(fld_sep)

    val_run = add_styled_text_run(paragraph, default_text, fonts, size_pt)
    val_run._r.set(qn("xml:space"), "preserve")

    end_run = paragraph.add_run()
    set_rpr_fonts(end_run._r.get_or_add_rPr(), fonts["latin_body"], fonts["chinese_body"], size_pt=size_pt)
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    end_run._r.append(fld_end)


def configure_footer(
    paragraph: Any,
    fonts: dict[str, str],
    size_pt: float,
    prefix: str = "",
) -> None:
    """Render '[prefix　]第 [PAGE] 页（共 [NUMPAGES] 页）' using compliant Word fields."""
    clear_paragraph(paragraph)
    paragraph.style = "Footer"
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if prefix:
        add_styled_text_run(paragraph, f"{prefix}\u3000", fonts, size_pt)
    add_styled_text_run(paragraph, "第 ", fonts, size_pt)
    append_field(paragraph, "PAGE", "1", fonts, size_pt)
    add_styled_text_run(paragraph, " 页（共 ", fonts, size_pt)
    append_field(paragraph, "NUMPAGES", "1", fonts, size_pt)
    add_styled_text_run(paragraph, " 页）", fonts, size_pt)


def configure_header(
    paragraph: Any,
    fonts: dict[str, str],
    size_pt: float,
    header_text: str,
    profile_label: str | None = None,
) -> None:
    """Configure header text with optional profile badge and subtle bottom border."""
    clear_paragraph(paragraph)
    paragraph.style = "Header"
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    text = header_text.strip()
    if text and profile_label:
        if f"（{profile_label}）" not in text and f"({profile_label})" not in text:
            text = f"{text}（{profile_label}）"
    elif not text and profile_label:
        text = profile_label

    if text:
        add_styled_text_run(paragraph, text, fonts, size_pt)
        add_bottom_border(paragraph, sz_eighths=4, color="666666")


def configure_columns(section: Any, page: dict[str, Any]) -> None:
    """Configure multi-column layout (<w:cols>) when columns > 1."""
    columns = int(page.get("columns", 1) or 1)
    sect_pr = section._sectPr
    cols = sect_pr.find(qn("w:cols"))
    if columns <= 1:
        if cols is not None:
            sect_pr.remove(cols)
        return
    if cols is None:
        cols = OxmlElement("w:cols")
        sect_pr.append(cols)
    cols.set(qn("w:num"), str(columns))
    gap_mm = float(page.get("column_gap_mm", 14))
    cols.set(qn("w:space"), str(int(round(gap_mm * MM_TO_TWIPS))))
    cols.set(qn("w:equalWidth"), "1")
    if page.get("column_sep"):
        cols.set(qn("w:sep"), "1")
    elif qn("w:sep") in cols.attrib:
        del cols.attrib[qn("w:sep")]


def resolve_font_pair(fonts: dict[str, str], spec: dict[str, Any], *, heading: bool) -> tuple[str, str]:
    role = spec.get("font_role")
    if role == "auxiliary":
        return fonts["latin_body"], fonts.get("chinese_auxiliary", fonts["chinese_body"])
    if role == "heading" or heading:
        return fonts["latin_heading"], fonts["chinese_heading"]
    return fonts["latin_body"], fonts["chinese_body"]


def configure_style(
    styles: Any,
    name: str,
    spec: dict[str, Any],
    fonts: dict[str, str],
    *,
    heading: bool = False,
    create_if_missing: bool = False,
    base_style_name: str = "Normal",
) -> Any:
    try:
        style = styles[name]
    except KeyError:
        if not create_if_missing:
            raise
        style = styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        if base_style_name in styles:
            style.base_style = styles[base_style_name]

    latin_font, east_asia_font = resolve_font_pair(fonts, spec, heading=heading)
    set_run_fonts(style, latin_font, east_asia_font)
    style.font.size = Pt(float(spec.get("size_pt", 10.5)))
    style.font.bold = bool(spec.get("bold", False))

    paragraph = style.paragraph_format
    paragraph.space_before = Pt(float(spec.get("space_before_pt", 0)))
    paragraph.space_after = Pt(float(spec.get("space_after_pt", 0)))
    paragraph.keep_with_next = bool(spec.get("keep_with_next", False))
    paragraph.widow_control = True

    if "hanging_indent_pt" in spec and float(spec["hanging_indent_pt"]) > 0:
        hang = float(spec["hanging_indent_pt"])
        paragraph.left_indent = Pt(hang)
        paragraph.first_line_indent = Pt(-hang)
    else:
        if "left_indent_pt" in spec:
            paragraph.left_indent = Pt(float(spec["left_indent_pt"]))
        if "first_line_indent_pt" in spec:
            paragraph.first_line_indent = Pt(float(spec["first_line_indent_pt"]))

    if "line_spacing_min_pt" in spec:
        paragraph.line_spacing_rule = WD_LINE_SPACING.AT_LEAST
        paragraph.line_spacing = Pt(float(spec["line_spacing_min_pt"]))
    elif "line_spacing_multiple" in spec:
        paragraph.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
        paragraph.line_spacing = float(spec["line_spacing_multiple"])
    elif "line_spacing_exact_pt" in spec:
        paragraph.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        paragraph.line_spacing = Pt(float(spec["line_spacing_exact_pt"]))

    alignment = spec.get("alignment")
    if alignment == "center":
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif alignment == "right":
        paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    elif alignment == "left":
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    elif alignment == "justify":
        paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    if spec.get("snap_to_grid") is False:
        p_pr = style.element.get_or_add_pPr()
        set_snap_to_grid(p_pr, False)
    return style


def create_reference(
    config_path: Path,
    output_path: Path,
    *,
    preset: str | None = None,
    header_text: str | None = None,
    footer_prefix: str = "",
    profile_label: str | None = None,
) -> Path:
    raw_config = json.loads(config_path.read_text(encoding="utf-8-sig"))
    config, resolved_preset = resolve_preset_config(raw_config, preset)
    fonts = config["fonts"]
    tokens = config["styles"]
    page = config["document"]["page"]

    document = Document()
    configure_doc_defaults(document, fonts, tokens["body"])

    styles = document.styles
    # Core Word styles + Pandoc built-in mapped styles + custom teaching styles.
    style_specs: list[tuple[str, str, bool, bool]] = [
        ("Normal", "body", False, False),
        ("Body Text", "body", False, True),
        ("First Paragraph", "body", False, True),
        ("Compact", "option", False, True),
        ("Block Text", "body", False, True),
        ("List Paragraph", "body", False, True),
        ("Title", "document_title", True, False),
        ("Subtitle", "subtitle", False, False),
        ("Heading 1", "heading_1", True, False),
        ("Heading 2", "heading_2", True, False),
        ("Heading 3", "heading_3", True, False),
        ("Heading 4", "heading_4", True, True),
        ("Caption", "caption", False, False),
        ("Image Caption", "caption", False, True),
        ("Table Caption", "caption", False, True),
        ("Header", "header_footer", False, False),
        ("Footer", "header_footer", False, False),
        ("Question", "question", False, True),
        ("Option", "option", False, True),
        ("Knowledge Label", "knowledge_label", True, True),
        ("Answer Body", "answer_body", False, True),
        ("Answer Label", "answer_label", True, True),
    ]
    optional_tokens = [
        ("Student Info Bar", "student_info_bar", False),
        ("Exam Notice", "exam_notice", False),
        ("Section Banner", "section_banner", True),
        ("Question Group", "question_group", True),
        ("Tip Box", "tip_box", False),
        ("Answer Table Cell", "answer_table_cell", False),
    ]
    for word_name, token_name, heading, create_missing in style_specs:
        if token_name in tokens:
            configure_style(
                styles,
                word_name,
                tokens[token_name],
                fonts,
                heading=heading,
                create_if_missing=create_missing,
            )
    for word_name, token_name, heading in optional_tokens:
        if token_name in tokens:
            configure_style(
                styles,
                word_name,
                tokens[token_name],
                fonts,
                heading=heading,
                create_if_missing=True,
            )

    header_size = float(tokens.get("header_footer", {}).get("size_pt", 9))
    resolved_header = "高中理科教学资料" if header_text is None else header_text
    for section in document.sections:
        orientation = str(page.get("orientation", "portrait")).lower()
        section.orientation = WD_ORIENT.LANDSCAPE if orientation == "landscape" else WD_ORIENT.PORTRAIT
        section.page_width = Mm(float(page["width_mm"]))
        section.page_height = Mm(float(page["height_mm"]))
        section.top_margin = Mm(float(page["margin_top_mm"]))
        section.bottom_margin = Mm(float(page["margin_bottom_mm"]))
        section.left_margin = Mm(float(page["margin_left_mm"]))
        section.right_margin = Mm(float(page["margin_right_mm"]))
        section.header_distance = Mm(float(page["header_distance_mm"]))
        section.footer_distance = Mm(float(page["footer_distance_mm"]))
        configure_columns(section, page)

        configure_header(
            section.header.paragraphs[0],
            fonts,
            header_size,
            resolved_header,
            profile_label=profile_label,
        )
        configure_footer(
            section.footer.paragraphs[0],
            fonts,
            header_size,
            prefix=footer_prefix,
        )

    document.core_properties.title = "高中理科教学资料 DOCX 样式参考"
    subject_note = f"Portable reference document ({resolved_preset or 'custom'})"
    document.core_properties.subject = subject_note
    document.core_properties.comments = "Style reference template generated from style-tokens.json."
    output_path.parent.mkdir(parents=True, exist_ok=True)
    document.save(output_path)
    return output_path


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--config", type=Path, default=DEFAULT_CONFIG)
    parser.add_argument("--output", type=Path, default=SKILL_ROOT / "assets" / "reference.docx")
    parser.add_argument(
        "--preset",
        choices=["handout", "handout_loose", "worksheet", "exam_a4", "exam_a3"],
        default=None,
        help="Layout preset defined in style-tokens.json (defaults to config default_preset)",
    )
    parser.add_argument(
        "--header-text",
        default=None,
        help="Header title text (pass empty string '' to suppress header rule and text)",
    )
    parser.add_argument(
        "--footer-prefix",
        default="",
        help="Optional prefix before page numbers in footer, e.g. '物理试题'",
    )
    parser.add_argument(
        "--profile-label",
        choices=["学生版", "教师版"],
        default=None,
        help="Optional version badge appended to the header",
    )
    args = parser.parse_args()
    output = create_reference(
        args.config.resolve(),
        args.output.resolve(),
        preset=args.preset,
        header_text=args.header_text,
        footer_prefix=args.footer_prefix,
        profile_label=args.profile_label,
    )
    print(output)
    return 0


if __name__ == "__main__":
    sys.exit(main())
