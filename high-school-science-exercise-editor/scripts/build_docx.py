#!/usr/bin/env python3
"""Build student and teacher DOCX files from one portable Markdown source."""

from __future__ import annotations

import argparse
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

SKILL_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_CONFIG = SKILL_ROOT / "assets" / "style-tokens.json"
MM_TO_TWIPS = 56.6929133858

TEACHER_BLOCK = re.compile(
    r"^[ \t]*<!--\s*TEACHER_START\s*-->[ \t]*\r?\n"
    r".*?"
    r"^[ \t]*<!--\s*TEACHER_END\s*-->[ \t]*(?:\r?\n)?",
    re.MULTILINE | re.DOTALL,
)
STUDENT_BLOCK = re.compile(
    r"^[ \t]*<!--\s*STUDENT_START\s*-->[ \t]*\r?\n"
    r".*?"
    r"^[ \t]*<!--\s*STUDENT_END\s*-->[ \t]*(?:\r?\n)?",
    re.MULTILINE | re.DOTALL,
)
CLOZE_PATTERN = re.compile(r"<!--\s*CLOZE(?:\((\d+)\))?\s*:\s*(.*?)\s*-->")
ANSWER_SPACE_PATTERN = re.compile(r"^[ \t]*<!--\s*ANSWER_SPACE\s*:\s*(.*?)\s*-->[ \t]*$", re.MULTILINE)
PAGEBREAK = re.compile(r"^[ \t]*<!--\s*PAGEBREAK\s*-->[ \t]*$", re.MULTILINE)
OPENXML_PAGEBREAK = """```{=openxml}
<w:p><w:r><w:br w:type="page"/></w:r></w:p>
```"""


def validate_markers(text: str) -> None:
    """Validate paired block markers and reject unmatched or nested markers."""
    for label, start_pat, end_pat, block_pat in (
        ("teacher", r"<!--\s*TEACHER_START\s*-->", r"<!--\s*TEACHER_END\s*-->", TEACHER_BLOCK),
        ("student", r"<!--\s*STUDENT_START\s*-->", r"<!--\s*STUDENT_END\s*-->", STUDENT_BLOCK),
    ):
        starts = len(re.findall(start_pat, text))
        ends = len(re.findall(end_pat, text))
        if starts != ends:
            raise ValueError(f"Unmatched {label} markers: {starts} start(s), {ends} end(s).")
        if starts and len(block_pat.findall(text)) != starts:
            raise ValueError(
                f"{label.capitalize()} markers must be paired, non-nested, and placed on their own lines."
            )

    for outer_name, outer_pat, inner_name, inner_pat in (
        ("TEACHER", TEACHER_BLOCK, "STUDENT", r"<!--\s*STUDENT_(?:START|END)\s*-->"),
        ("STUDENT", STUDENT_BLOCK, "TEACHER", r"<!--\s*TEACHER_(?:START|END)\s*-->"),
    ):
        for match in outer_pat.finditer(text):
            if re.search(inner_pat, match.group(0)):
                raise ValueError(f"Nested {inner_name} marker inside {outer_name} block is not supported.")


def extract_title_header(text: str) -> str:
    """Extract the first Markdown H1 heading as default header text."""
    for line in text.splitlines():
        stripped = line.strip()
        if stripped.startswith("# "):
            title = stripped[2:].strip()
            title = re.sub(r"\{\{.*?\}\}", "", title).strip()
            return title or "高中理科教学资料"
    return "高中理科教学资料"


def render_cloze(match: re.Match[str], profile: str) -> str:
    """Render inline CLOZE as stable underline for student or bold-underlined answer for teacher."""
    width_raw, answer = match.group(1), match.group(2).strip()
    if profile == "student":
        width = int(width_raw) if width_raw else 8
        width = max(4, min(width, 24))
        return "_" * width
    if "$" in answer:
        return f"[{answer}]{{.underline}}"
    return f"[**{answer}**]{{.underline}}"


def parse_answer_space_spec(raw_spec: str) -> tuple[float, str, str]:
    """Parse '50mm, style=blank, teacher=omit' or 'lines=5' into (height_mm, style, teacher_mode)."""
    height_mm = 45.0
    style = "blank"
    teacher_mode = "omit"

    parts = [part.strip() for part in raw_spec.split(",") if part.strip()]
    for idx, part in enumerate(parts):
        lower = part.lower()
        if idx == 0 and "=" not in part:
            if lower.endswith("mm"):
                height_mm = float(lower[:-2].strip())
                continue
            if lower.endswith("cm"):
                height_mm = float(lower[:-2].strip()) * 10.0
                continue
        if "=" in part:
            key, val = [item.strip().lower() for item in part.split("=", 1)]
            if key == "height":
                height_mm = float(val[:-2].strip()) * 10.0 if val.endswith("cm") else float(val.rstrip("m").strip())
            elif key == "lines":
                height_mm = float(val) * 10.0
            elif key == "style":
                if val not in ("blank", "box", "lines"):
                    raise ValueError(f"Unsupported ANSWER_SPACE style '{val}'. Expected blank, box, or lines.")
                style = val
            elif key == "teacher":
                if val not in ("omit", "keep"):
                    raise ValueError(f"Unsupported ANSWER_SPACE teacher option '{val}'. Expected omit or keep.")
                teacher_mode = val
            else:
                raise ValueError(f"Unknown ANSWER_SPACE option '{key}'.")
        else:
            raise ValueError(f"Invalid ANSWER_SPACE specification: '{raw_spec}'.")

    if not (5.0 <= height_mm <= 240.0):
        raise ValueError(f"ANSWER_SPACE height {height_mm}mm is out of allowed range [5, 240].")
    return height_mm, style, teacher_mode


def build_answer_space_openxml(height_mm: float, style: str) -> str:
    """Emit a native borderless/boxed/lined OpenXML cantSplit table for answer space."""
    if style == "lines":
        line_count = max(1, int(round(height_mm / 10.0)))
        row_twips = int(round(10.0 * MM_TO_TWIPS))
        border_xml = (
            '<w:tblBorders>'
            '<w:top w:val="none"/><w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
            '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>'
            '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>'
            '</w:tblBorders>'
        )
        rows_xml = "".join(
            f'<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="{row_twips}" w:hRule="atLeast"/></w:trPr>'
            '<w:tc><w:tcPr><w:tcW w:w="9000" w:type="dxa"/></w:tcPr><w:p/></w:tc></w:tr>'
            for _ in range(line_count)
        )
        desc = "answer-space-lines"
    else:
        twips = int(round(height_mm * MM_TO_TWIPS))
        if style == "box":
            border_xml = (
                '<w:tblBorders>'
                '<w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
                '<w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
                '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
                '<w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
                '<w:insideH w:val="none"/><w:insideV w:val="none"/>'
                '</w:tblBorders>'
            )
            desc = "answer-space-box"
        else:
            border_xml = (
                '<w:tblBorders>'
                '<w:top w:val="none"/><w:left w:val="none"/>'
                '<w:bottom w:val="none"/><w:right w:val="none"/>'
                '<w:insideH w:val="none"/><w:insideV w:val="none"/>'
                '</w:tblBorders>'
            )
            desc = "answer-space"
        rows_xml = (
            f'<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="{twips}" w:hRule="atLeast"/></w:trPr>'
            '<w:tc><w:tcPr><w:tcW w:w="9000" w:type="dxa"/></w:tcPr><w:p/></w:tc></w:tr>'
        )

    return (
        "```{=openxml}\n"
        "<w:tbl><w:tblPr>"
        '<w:tblW w:w="5000" w:type="pct"/>'
        f'<w:tblDescription w:val="{desc}"/>'
        f"{border_xml}"
        "</w:tblPr>"
        '<w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid>'
        f"{rows_xml}"
        "</w:tbl>\n"
        "```"
    )


def render_answer_space(match: re.Match[str], profile: str) -> str:
    height_mm, style, teacher_mode = parse_answer_space_spec(match.group(1))
    if profile == "teacher" and teacher_mode == "omit":
        return ""
    return build_answer_space_openxml(height_mm, style)


def render_profile(text: str, profile: str) -> str:
    """Resolve all five control directives into clean Pandoc Markdown for the target profile."""
    validate_markers(text)
    if profile == "student":
        result = TEACHER_BLOCK.sub("", text)
        result = re.sub(
            r"^[ \t]*<!--\s*STUDENT_(?:START|END)\s*-->[ \t]*\r?\n?",
            "",
            result,
            flags=re.MULTILINE,
        )
    else:
        result = STUDENT_BLOCK.sub("", text)
        result = re.sub(
            r"^[ \t]*<!--\s*TEACHER_(?:START|END)\s*-->[ \t]*\r?\n?",
            "",
            result,
            flags=re.MULTILINE,
        )

    result = CLOZE_PATTERN.sub(lambda m: render_cloze(m, profile), result)
    result = ANSWER_SPACE_PATTERN.sub(lambda m: render_answer_space(m, profile), result)
    result = PAGEBREAK.sub(OPENXML_PAGEBREAK, result)
    result = re.sub(r"\n{4,}", "\n\n\n", result)
    return result


def run_pandoc(source: Path, output: Path, reference: Path, resource_root: Path) -> None:
    command = [
        "pandoc",
        str(source),
        "--from=markdown+tex_math_dollars+raw_attribute+bracketed_spans",
        "--to=docx",
        "--standalone",
        f"--reference-doc={reference}",
        f"--resource-path={resource_root}",
        f"--output={output}",
    ]
    subprocess.run(command, check=True)


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path, help="Markdown source with optional dual-version markers")
    parser.add_argument("--output-dir", type=Path, required=True)
    parser.add_argument("--mode", choices=["both", "student", "teacher"], default="both")
    parser.add_argument("--reference-doc", type=Path, default=None)
    parser.add_argument(
        "--preset",
        choices=["handout", "handout_loose", "worksheet", "exam_a4", "exam_a3"],
        default=None,
        help="Layout preset from style-tokens.json when auto-generating reference DOCX",
    )
    parser.add_argument("--config", type=Path, default=DEFAULT_CONFIG)
    parser.add_argument("--basename", help="Output base name; defaults to the source stem")
    parser.add_argument("--header-text", default=None, help="Header text (defaults to first H1 title)")
    parser.add_argument("--no-profile-header", action="store_true", help="Do not append 学生版/教师版 to header")
    parser.add_argument("--footer-prefix", default="", help="Optional prefix before page number in footer")
    parser.add_argument("--no-postprocess", action="store_true", help="Skip postprocess_docx refinement")
    parser.add_argument(
        "--dry-run-markdown",
        action="store_true",
        help="Write rendered profile Markdown files to output-dir without invoking Pandoc",
    )
    args = parser.parse_args()

    source = args.source.resolve()
    if not source.is_file():
        parser.error(f"Source does not exist: {source}")
    if not args.dry_run_markdown and shutil.which("pandoc") is None:
        parser.error(
            "Pandoc is required for DOCX conversion (or pass --dry-run-markdown). "
            "Install Pandoc from https://pandoc.org/installing.html"
        )

    output_dir = args.output_dir.resolve()
    output_dir.mkdir(parents=True, exist_ok=True)
    basename = args.basename or source.stem
    text = source.read_text(encoding="utf-8-sig")
    validate_markers(text)

    profiles = ["student", "teacher"] if args.mode == "both" else [args.mode]
    suffixes = {"student": "学生版", "teacher": "教师版"}
    header_text = extract_title_header(text) if args.header_text is None else args.header_text
    config_path = args.config.resolve()

    if args.dry_run_markdown:
        for profile in profiles:
            rendered_md = render_profile(text, profile)
            md_out = output_dir / f"{basename}_{suffixes[profile]}.md"
            md_out.write_text(rendered_md, encoding="utf-8")
            print(md_out)
        return 0

    from create_reference_docx import create_reference
    from postprocess_docx import postprocess_docx

    with tempfile.TemporaryDirectory(prefix="science-exercise-docx-") as temp_name:
        temp_dir = Path(temp_name)
        custom_ref = args.reference_doc.resolve() if args.reference_doc else None
        if custom_ref and not custom_ref.is_file():
            parser.error(f"Reference DOCX does not exist: {custom_ref}")

        for profile in profiles:
            profile_label = None if args.no_profile_header else suffixes[profile]
            if custom_ref:
                reference = custom_ref
            else:
                reference = create_reference(
                    config_path,
                    temp_dir / f"reference_{profile}.docx",
                    preset=args.preset,
                    header_text=header_text,
                    footer_prefix=args.footer_prefix,
                    profile_label=profile_label,
                )

            rendered_md_path = temp_dir / f"{profile}.md"
            rendered_md_path.write_text(render_profile(text, profile), encoding="utf-8")
            output = output_dir / f"{basename}_{suffixes[profile]}.docx"
            try:
                run_pandoc(rendered_md_path, output, reference, source.parent)
            except subprocess.CalledProcessError as exc:
                print(f"Pandoc failed with exit code {exc.returncode}.", file=sys.stderr)
                return exc.returncode or 1

            if not args.no_postprocess:
                postprocess_docx(
                    output,
                    config_path=config_path,
                    preset=args.preset,
                    header_text=header_text if custom_ref else None,
                    footer_prefix=args.footer_prefix if custom_ref and args.footer_prefix else None,
                    profile_label=profile_label if custom_ref else None,
                    sanitize_student=(profile == "student"),
                )
            print(output)
    return 0


if __name__ == "__main__":
    sys.exit(main())
