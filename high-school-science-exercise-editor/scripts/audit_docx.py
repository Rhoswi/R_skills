#!/usr/bin/env python3
"""Heuristic DOCX structure and layout audit; visual and subject review remain required."""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import sys
import zipfile
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "v": "urn:schemas-microsoft-com:vml",
    "asvg": "http://schemas.microsoft.com/office/drawing/2016/SVG/main",
}
TWIPS_PER_MM = 56.6929133858
PAGE_SIZE_TARGETS_MM = {
    "a4": [(210.0, 297.0), (297.0, 210.0)],
    "a3": [(420.0, 297.0), (297.0, 420.0)],
    "8k": [(368.0, 260.0), (385.0, 270.0), (390.0, 270.0)],
}
MM_TOLERANCE = 4.0

FORBIDDEN_STUDENT_LABELS = (
    "【答案】",
    "【解析】",
    "【逐项分析】",
    "【评分要点】",
    "【评分标准】",
    "【参考答案】",
    "【思路点拨】",
    "【错因诊断】",
    "【规范解答】",
)
RAW_LATEX_RE = re.compile(
    r"\\(?:frac|sqrt|mathrm|text|overrightarrow|Delta|alpha|beta|theta|times|cdot|rightleftharpoons)\b|\$\$"
)
FIGURE_REF_RE = re.compile(r"(?:如图|下图|图\s*\d+|如图所示|见图)")
TEXT_EQUATION_RE = re.compile(
    r"(?:[A-Za-zα-ωΑ-Ω][A-Za-z0-9α-ωΑ-Ω]*\s*[=＝]\s*[^，。；\n]{1,30}/[^，。；\n]{1,20})"
)


def w_tag(local: str) -> str:
    return f"{{{NS['w']}}}{local}"


def extract_paragraph_text(p_el: ET.Element) -> str:
    parts = [node.text or "" for node in p_el.findall(".//w:t", NS)]
    parts.extend(node.text or "" for node in p_el.findall(".//m:t", NS))
    return "".join(parts)


def paragraph_has_image(p_el: ET.Element) -> bool:
    return (
        p_el.find(".//a:blip", NS) is not None
        or p_el.find(".//v:imagedata", NS) is not None
        or p_el.find(".//asvg:svgBlip", NS) is not None
    )


def paragraph_has_math(p_el: ET.Element) -> bool:
    return p_el.find(".//m:oMath", NS) is not None or p_el.find(".//m:oMathPara", NS) is not None


def collect_exact_styles(styles_root: ET.Element) -> set[str]:
    """Identify styleIds whose effective lineRule is exact."""
    direct_rule: dict[str, tuple[str | None, str | None]] = {}
    for style in styles_root.findall("w:style", NS):
        sid = style.get(w_tag("styleId"))
        if not sid:
            continue
        based_on_el = style.find("w:basedOn", NS)
        based_on = based_on_el.get(w_tag("val")) if based_on_el is not None else None
        p_pr = style.find("w:pPr", NS)
        spacing = p_pr.find("w:spacing", NS) if p_pr is not None else None
        line_rule = spacing.get(w_tag("lineRule")) if spacing is not None else None
        direct_rule[sid] = (line_rule, based_on)

    exact_styles: set[str] = set()
    for sid in direct_rule:
        cur: str | None = sid
        seen: set[str] = set()
        while cur and cur not in seen and cur in direct_rule:
            seen.add(cur)
            rule, parent = direct_rule[cur]
            if rule == "exact":
                exact_styles.add(sid)
                break
            if rule in ("atLeast", "auto"):
                break
            cur = parent
    return exact_styles


def matches_page_preset(w_mm: float, h_mm: float, mode: str) -> bool:
    if mode == "any":
        return True
    keys = ["a4", "a3", "8k"] if mode == "auto" else [mode]
    for key in keys:
        for tw, th in PAGE_SIZE_TARGETS_MM[key]:
            if abs(w_mm - tw) <= MM_TOLERANCE and abs(h_mm - th) <= MM_TOLERANCE:
                return True
    return False


def audit_images(archive: zipfile.ZipFile, names: set[str], doc_root: ET.Element, warnings: list[str], errors: list[str], stats: dict[str, Any]) -> None:
    media_files = {name for name in names if name.startswith("word/media/") and not name.endswith("/")}
    stats["images"] = len(media_files)

    blips = doc_root.findall(".//a:blip", NS)
    svg_blips = doc_root.findall(".//asvg:svgBlip", NS)
    vml_imgs = doc_root.findall(".//v:imagedata", NS)
    stats["drawing_refs"] = len(blips) + len(svg_blips) + len(vml_imgs)

    if stats["images"] and not stats["drawing_refs"]:
        warnings.append("Media parts exist in word/media/ but no drawing references were found in document.xml.")

    rels_path = "word/_rels/document.xml.rels"
    if rels_path not in names:
        return

    try:
        rels_root = ET.fromstring(archive.read(rels_path))
    except ET.ParseError as exc:
        errors.append(f"Invalid relationships XML ({rels_path}): {exc}")
        return

    rel_map: dict[str, tuple[str, str]] = {}
    for rel in rels_root:
        rid = rel.get("Id")
        target = rel.get("Target", "")
        target_mode = rel.get("TargetMode", "Internal")
        if rid:
            rel_map[rid] = (target, target_mode)

    referenced_ids: list[str] = []
    for node in blips + svg_blips:
        rid = node.get(f"{{{NS['r']}}}embed") or node.get(f"{{{NS['r']}}}link")
        if rid:
            referenced_ids.append(rid)
    for node in vml_imgs:
        rid = node.get(f"{{{NS['r']}}}id")
        if rid:
            referenced_ids.append(rid)

    broken = 0
    external = 0
    for rid in referenced_ids:
        if rid not in rel_map:
            broken += 1
            continue
        target, mode = rel_map[rid]
        if mode == "External":
            external += 1
            continue
        norm_target = target.lstrip("/")
        if not norm_target.startswith("word/"):
            norm_target = f"word/{norm_target}"
        if norm_target not in names:
            broken += 1

    if broken:
        errors.append(f"Found {broken} broken embedded image relationship(s) in document.xml.rels.")
    if external:
        warnings.append(f"Found {external} externally linked image(s); embed images directly for offline portability.")


def audit_figure_proximity(doc_root: ET.Element, stats: dict[str, Any], errors: list[str], warnings: list[str]) -> None:
    """Check whether paragraphs mentioning '如图/下图/图X' have nearby figures."""
    paragraphs = doc_root.findall(".//w:body/w:p", NS)
    table_paras_with_img = set()
    for tbl in doc_root.findall(".//w:body/w:tbl", NS):
        if tbl.find(".//a:blip", NS) is not None or tbl.find(".//v:imagedata", NS) is not None:
            for p in tbl.findall(".//w:p", NS):
                table_paras_with_img.add(p)

    all_paras = doc_root.findall(".//w:body//w:p", NS)
    ref_indices = [idx for idx, p in enumerate(all_paras) if FIGURE_REF_RE.search(extract_paragraph_text(p))]
    stats["figure_references"] = len(ref_indices)
    if not ref_indices:
        return

    if stats.get("drawing_refs", 0) == 0:
        errors.append(
            f"Text contains {len(ref_indices)} figure reference(s) (e.g. '如图'/'下图') but zero images are embedded."
        )
        return

    unpaired = 0
    for idx in ref_indices:
        p = all_paras[idx]
        if p in table_paras_with_img:
            continue
        window = all_paras[max(0, idx - 1) : min(len(all_paras), idx + 5)]
        if not any(paragraph_has_image(item) or item in table_paras_with_img for item in window):
            unpaired += 1
    if unpaired:
        warnings.append(
            f"{unpaired} figure reference paragraph(s) have no image within the same table or nearby paragraphs; verify per-question figure placement manually."
        )


def audit_paragraphs_and_style_rules(
    doc_root: ET.Element,
    exact_styles: set[str],
    *,
    profile: str,
    no_answer_lines: bool,
    warnings: list[str],
    errors: list[str],
    stats: dict[str, Any],
) -> None:
    paragraphs = doc_root.findall(".//w:body//w:p", NS)
    body_paragraphs = doc_root.findall(".//w:body/w:p", NS)

    omath_exact_risk = 0
    raw_latex_hits = 0
    bad_numbering_hits = 0
    space_aligned_options = 0
    hidden_leak_runs = 0
    white_leak_runs = 0
    answer_line_hits = 0

    for p in paragraphs:
        text = extract_paragraph_text(p)
        stripped = text.strip()

        if paragraph_has_math(p):
            p_pr = p.find("w:pPr", NS)
            spacing = p_pr.find("w:spacing", NS) if p_pr is not None else None
            p_rule = spacing.get(w_tag("lineRule")) if spacing is not None else None
            p_style_el = p_pr.find("w:pStyle", NS) if p_pr is not None else None
            p_style = p_style_el.get(w_tag("val")) if p_style_el is not None else None
            if p_rule == "exact" or (p_rule is None and p_style in exact_styles):
                omath_exact_risk += 1

        if RAW_LATEX_RE.search(text):
            raw_latex_hits += 1

        if re.match(r"^\d+、", stripped) or re.match(r"^（[0-9一二三四五六七八九十]+）[、.．]", stripped) or re.match(r"^[一二三四五六七八九十]+[.．]", stripped):
            bad_numbering_hits += 1

        if re.search(r"(?:^|\s)A[.．]\s*.+?\s{3,}B[.．]", text):
            space_aligned_options += 1

        if no_answer_lines:
            p_pr = p.find("w:pPr", NS)
            has_bottom_rule = p_pr is not None and p_pr.find("w:pBdr/w:bottom", NS) is not None
            if (not stripped and has_bottom_rule) or re.match(r"^_{4,}$", stripped) or re.match(r"^答[:：]\s*$", stripped):
                answer_line_hits += 1

        if profile == "student":
            for r in p.findall(".//w:r", NS):
                r_text = "".join(t.text or "" for t in r.findall("w:t", NS)).strip()
                if not r_text:
                    continue
                r_pr = r.find("w:rPr", NS)
                if r_pr is None:
                    continue
                vanish = r_pr.find("w:vanish", NS)
                if vanish is not None and vanish.get(w_tag("val"), "1") != "0":
                    hidden_leak_runs += 1
                color = r_pr.find("w:color", NS)
                if color is not None and (color.get(w_tag("val")) or "").upper() in ("FFFFFF", "FFF"):
                    white_leak_runs += 1

    # Detect >= 4 consecutive pure blank paragraphs in top-level body.
    max_blank_streak = 0
    streak = 0
    for p in body_paragraphs:
        if not extract_paragraph_text(p).strip() and not paragraph_has_image(p) and not paragraph_has_math(p) and p.find(".//w:br", NS) is None:
            streak += 1
            max_blank_streak = max(max_blank_streak, streak)
        else:
            streak = 0

    if omath_exact_risk:
        warnings.append(
            f"{omath_exact_risk} paragraph(s) contain OMML formulas with 'exact' line spacing; run postprocess_docx.py or switch to 'atLeast' to prevent vertical clipping."
        )
    if raw_latex_hits:
        errors.append(f"Found {raw_latex_hits} paragraph(s) with raw unconverted LaTeX tokens (e.g. \\frac, \\sqrt, $$).")
    if bad_numbering_hits:
        warnings.append(
            f"Found {bad_numbering_hits} paragraph(s) violating Chinese hierarchy punctuation (e.g. '1、', '（1）、', or '一.')."
        )
    if space_aligned_options:
        warnings.append(
            f"Found {space_aligned_options} paragraph(s) aligning A/B/C/D options with 3+ spaces; use a borderless table instead."
        )
    if max_blank_streak >= 4:
        warnings.append(
            f"Found {max_blank_streak} consecutive empty body paragraphs; use explicit page breaks or borderless ANSWER_SPACE tables instead."
        )
    if no_answer_lines and answer_line_hits:
        warnings.append(
            f"Found {answer_line_hits} possible answer underline / bottom-border / bare '答：' line(s) while --no-answer-lines is active."
        )
    if hidden_leak_runs:
        warnings.append(f"Student file contains {hidden_leak_runs} hidden (w:vanish) text run(s); check for leaked answers.")
    if white_leak_runs:
        warnings.append(f"Student file contains {white_leak_runs} white-colored text run(s); check for concealed answers.")
    stats["omath_exact_risk"] = omath_exact_risk


def extract_snapshot(path: Path) -> dict[str, Any]:
    """Extract normalized body text hash, headings, and drawing counts for dual-version comparison."""
    with zipfile.ZipFile(path) as archive:
        root = ET.fromstring(archive.read("word/document.xml"))
        all_text = "".join(node.text or "" for node in root.findall(".//w:t", NS))
        norm_hash = hashlib.sha256(re.sub(r"\s+", "", all_text).encode("utf-8")).hexdigest()
        headings = []
        for p in root.findall(".//w:body/w:p", NS):
            p_style = p.find("w:pPr/w:pStyle", NS)
            sid = p_style.get(w_tag("val")) if p_style is not None else ""
            if sid in ("Heading1", "Heading2", "Heading 1", "Heading 2"):
                headings.append(extract_paragraph_text(p).strip())
        drawings = len(root.findall(".//a:blip", NS)) + len(root.findall(".//v:imagedata", NS))
        return {"text_hash": norm_hash, "headings": headings, "drawings": drawings}


def audit(
    path: Path,
    profile: str,
    require_formulas: bool,
    *,
    page_size: str = "auto",
    no_answer_lines: bool = False,
    compare_with: Path | None = None,
) -> tuple[list[str], list[str], dict[str, Any]]:
    errors: list[str] = []
    warnings: list[str] = []
    stats: dict[str, Any] = {
        "formulas": 0,
        "images": 0,
        "drawing_refs": 0,
        "sections": 0,
        "section_details": [],
        "figure_references": 0,
    }

    if not path.is_file():
        return [f"File does not exist: {path}"], warnings, stats
    if path.suffix.lower() != ".docx":
        errors.append("Expected a .docx file.")

    try:
        with zipfile.ZipFile(path) as archive:
            bad_member = archive.testzip()
            if bad_member:
                errors.append(f"Corrupt ZIP member: {bad_member}")
            names = set(archive.namelist())
            required = {"[Content_Types].xml", "word/document.xml", "word/styles.xml"}
            missing = sorted(required - names)
            if missing:
                errors.append("Missing DOCX parts: " + ", ".join(missing))
                return errors, warnings, stats

            try:
                root = ET.fromstring(archive.read("word/document.xml"))
                styles_root = ET.fromstring(archive.read("word/styles.xml"))
            except ET.ParseError as exc:
                errors.append(f"Invalid XML: {exc}")
                return errors, warnings, stats

            body_text = "".join(node.text or "" for node in root.findall(".//w:t", NS))
            aux_texts: list[str] = []
            for name in sorted(names):
                if (
                    re.match(r"^word/(?:header|footer)\d*\.xml$", name)
                    or name in ("word/comments.xml", "word/footnotes.xml", "word/endnotes.xml", "docProps/core.xml")
                ):
                    try:
                        aux_root = ET.fromstring(archive.read(name))
                        aux_texts.append("".join(aux_root.itertext()))
                    except ET.ParseError:
                        warnings.append(f"Unable to parse XML part: {name}")
            combined_text = body_text + "\n" + "\n".join(aux_texts)

            stats["formulas"] = len(root.findall(".//m:oMath", NS))
            audit_images(archive, names, root, warnings, errors, stats)
            audit_figure_proximity(root, stats, errors, warnings)

            if root.findall(".//w:altChunk", NS):
                errors.append("Found w:altChunk; content may not be a fully editable native DOCX body.")
            if any(name.endswith("vbaProject.bin") for name in names):
                errors.append("Unexpected macro payload found in DOCX.")
            if "{{" in combined_text or "}}" in combined_text or re.search(r"\bTODO\b", combined_text):
                errors.append("Unresolved template placeholders or TODO markers found.")
            if re.search(r"(?:TEACHER_START|TEACHER_END|STUDENT_START|STUDENT_END|PAGEBREAK|ANSWER_SPACE|CLOZE(?:\(\d+\))?:)", combined_text):
                errors.append("Unprocessed source control markers found.")

            if TEXT_EQUATION_RE.search(body_text):
                warnings.append("Possible equations in ordinary text; inspect native OMML coverage and fractions manually.")

            if profile == "student":
                forbidden = [label for label in FORBIDDEN_STUDENT_LABELS if label in combined_text]
                if forbidden:
                    errors.append("Student file contains teacher labels: " + ", ".join(forbidden))
                if "教师版" in combined_text:
                    errors.append("Student file contains '教师版' label in body, headers/footers, or properties.")
                if re.search(r"参考答案|正确答案|答案与解析|逐题解析|评分标准", body_text):
                    warnings.append("Possible answer heading in student text; inspect surrounding content manually.")
                if "word/comments.xml" in names:
                    warnings.append("Student file contains word/comments.xml; verify comments do not leak answers.")
            elif profile == "teacher":
                if "【答案】" not in body_text and "答案" not in body_text:
                    errors.append("Teacher file has no 【答案】 label or answer section.")
                elif "【答案】" not in body_text:
                    warnings.append("Teacher file has no standard 【答案】 label; confirm tabular/inline answer format is intentional.")
                if "【解析】" not in body_text and "【规范解答】" not in body_text:
                    warnings.append("Teacher file has no 【解析】/【规范解答】 label; confirm this is intentional.")

            if require_formulas and stats["formulas"] == 0:
                errors.append("No native OMML formulas found.")

            exact_styles = collect_exact_styles(styles_root)
            audit_paragraphs_and_style_rules(
                root,
                exact_styles,
                profile=profile,
                no_answer_lines=no_answer_lines,
                warnings=warnings,
                errors=errors,
                stats=stats,
            )

            sections = root.findall(".//w:sectPr", NS)
            stats["sections"] = len(sections)
            if not sections:
                warnings.append("No explicit section properties found; page size cannot be checked.")
            for index, section in enumerate(sections, start=1):
                page_sz = section.find("w:pgSz", NS)
                if page_sz is None:
                    warnings.append(f"Section {index}: no explicit page size.")
                    continue
                w_twips = int(page_sz.get(w_tag("w"), "0"))
                h_twips = int(page_sz.get(w_tag("h"), "0"))
                w_mm = round(w_twips / TWIPS_PER_MM, 1)
                h_mm = round(h_twips / TWIPS_PER_MM, 1)
                orient = page_sz.get(w_tag("orient")) or ("landscape" if w_twips > h_twips else "portrait")
                cols_el = section.find("w:cols", NS)
                cols = int(cols_el.get(w_tag("num"), "1")) if cols_el is not None else 1
                stats["section_details"].append({"section": index, "w_mm": w_mm, "h_mm": h_mm, "orientation": orient, "columns": cols})
                if not matches_page_preset(w_mm, h_mm, page_size):
                    warnings.append(f"Section {index}: page size {w_mm} × {h_mm} mm does not match target '{page_size}'.")

            if compare_with is not None:
                cmp_path = compare_with.resolve()
                if not cmp_path.is_file():
                    errors.append(f"Comparison file does not exist: {cmp_path}")
                else:
                    snap_self = extract_snapshot(path)
                    snap_other = extract_snapshot(cmp_path)
                    if snap_self["text_hash"] == snap_other["text_hash"]:
                        errors.append("Dual-version comparison failed: both DOCX files have identical body text.")
                    if abs(snap_self["drawings"] - snap_other["drawings"]) > 0 and profile == "student" and snap_self["drawings"] > snap_other["drawings"]:
                        warnings.append(
                            f"Student file has more embedded drawings ({snap_self['drawings']}) than comparison file ({snap_other['drawings']})."
                        )
                    stats["compare"] = {
                        "other_file": str(cmp_path),
                        "self_drawings": snap_self["drawings"],
                        "other_drawings": snap_other["drawings"],
                        "self_headings": len(snap_self["headings"]),
                        "other_headings": len(snap_other["headings"]),
                    }
    except zipfile.BadZipFile:
        errors.append("Not a valid DOCX/ZIP container.")
    except OSError as exc:
        errors.append(f"Unable to read file: {exc}")
    return errors, warnings, stats


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("docx", type=Path)
    parser.add_argument("--profile", choices=["student", "teacher", "generic"], default="generic")
    parser.add_argument("--require-formulas", action="store_true")
    parser.add_argument("--page-size", choices=["auto", "a4", "a3", "8k", "any"], default="auto")
    parser.add_argument("--no-answer-lines", action="store_true", help="Warn on suspected underline/box/答： answer lines")
    parser.add_argument("--compare-with", type=Path, default=None, help="Compare against sibling student/teacher DOCX")
    parser.add_argument("--json", action="store_true", help="Print structured JSON report")
    args = parser.parse_args()

    path = args.docx.resolve()
    errors, warnings, stats = audit(
        path,
        args.profile,
        args.require_formulas,
        page_size=args.page_size,
        no_answer_lines=args.no_answer_lines,
        compare_with=args.compare_with,
    )

    if args.json:
        payload = {
            "file": str(path),
            "profile": args.profile,
            "status": "FAIL" if errors else ("PASS_WITH_WARNINGS" if warnings else "PASS"),
            "errors": errors,
            "warnings": warnings,
            "stats": stats,
        }
        print(json.dumps(payload, ensure_ascii=False, indent=2))
        return 1 if errors else 0

    print(f"File: {path}")
    print(
        f"Profile: {args.profile}; formulas: {stats['formulas']}; images: {stats['images']} "
        f"(refs: {stats['drawing_refs']}); sections: {stats['sections']} {stats['section_details']}"
    )
    for item in errors:
        print(f"ERROR: {item}")
    for item in warnings:
        print(f"WARNING: {item}")
    if not errors and not warnings:
        print(
            "PASS: limited structural checks only. This does not establish complete answers, correct formulas, "
            "student-version privacy, images, layout, or scientific accuracy. Visual and subject review are required."
        )
    elif not errors:
        print(
            "PASS WITH WARNINGS: limited structural checks only; answer alignment, formulas, layout, "
            "and subject accuracy require manual review."
        )
    else:
        print("FAIL: fix blocking issues before delivery.")
    return 1 if errors else 0


if __name__ == "__main__":
    sys.exit(main())
