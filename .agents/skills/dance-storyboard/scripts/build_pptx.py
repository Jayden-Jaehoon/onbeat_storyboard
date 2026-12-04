#!/usr/bin/env python3
"""
OnBeat Dance Performance Storyboard -> 16:9 Light-Mode PowerPoint (.pptx) Builder.
Supports Korean (ko), English (en), and Japanese (ja) storyboard versions sharing one images/ folder.

Usage:
    python build_pptx.py <project_dir> [--lang all|ko|en|ja] [--output <path>]

Example:
    python .agents/skills/dance-storyboard/scripts/build_pptx.py projects/2026-3-iconicbymistake
"""

from __future__ import annotations

import argparse
import io
import re
import sys
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from PIL import Image, ImageOps
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

# ---------------------------------------------------------------------------
# Theme, Localization & Typography Constants (Light Mode, Print-Friendly)
# ---------------------------------------------------------------------------

SUPPORTED_LANGS = ("ko", "en", "ja")

LOCALE: Dict[str, Dict[str, str]] = {
    "ko": {
        "font": "Malgun Gothic",
        "default_subtitle": "댄스 퍼포먼스 촬영 스토리보드",
        "cuts_count": "{n} 컷",
        "images_attached": "{attached} / {total} 컷 ({imgs}장)",
        "cut_overview_header": "CUT OVERVIEW  (타임코드 · 구간 요약)",
        "more_cuts": "... 외 {rem}컷",
        "waiting_title": "캡처 이미지 대기 중",
        "waiting_hint": "images/{n:02d}.png  또는  images/{n:02d}-1.png, {n:02d}-2.png",
        "memo_prefix": "메모: ",
        "direction_header": "연출 및 촬영 디렉션",
        "checklist_title": "촬영 현장 체크리스트 및 추가 촬영 옵션",
        "onset_notes": "ON-SET NOTES  (현장 수기 메모)",
        "footer_checklist": "OnBeat Storyboard  |  Filming Checklist",
    },
    "en": {
        "font": "Segoe UI",
        "default_subtitle": "Dance Performance Filming Storyboard",
        "cuts_count": "{n} Cuts",
        "images_attached": "{attached} / {total} Cuts ({imgs} imgs)",
        "cut_overview_header": "CUT OVERVIEW  (Timecode · Section Summary)",
        "more_cuts": "... +{rem} more cuts",
        "waiting_title": "Waiting for Capture Image",
        "waiting_hint": "images/{n:02d}.png  or  images/{n:02d}-1.png, {n:02d}-2.png",
        "memo_prefix": "Note: ",
        "direction_header": "DIRECTING & FILMING NOTES",
        "checklist_title": "On-Set Filming Checklist & Optional Takes",
        "onset_notes": "ON-SET NOTES",
        "footer_checklist": "OnBeat Storyboard  |  Filming Checklist",
    },
    "ja": {
        "font": "Meiryo",
        "default_subtitle": "ダンスパフォーマンス撮影ストーリーボード",
        "cuts_count": "{n} カット",
        "images_attached": "{attached} / {total} カット ({imgs}枚)",
        "cut_overview_header": "CUT OVERVIEW  (タイムコード・セクション概要)",
        "more_cuts": "... 他 {rem}カット",
        "waiting_title": "キャプチャ画像 待機中",
        "waiting_hint": "images/{n:02d}.png  または  images/{n:02d}-1.png, {n:02d}-2.png",
        "memo_prefix": "メモ: ",
        "direction_header": "演出・撮影ディレクション",
        "checklist_title": "撮影現場チェックリスト・追加撮影オプション",
        "onset_notes": "ON-SET NOTES  (現場手書きメモ)",
        "footer_checklist": "OnBeat Storyboard  |  Filming Checklist",
    },
}

PLACEHOLDER_SKIP_TOKENS = (
    "이미지 첨부",
    "이미지 미첨부",
    "attach image",
    "no image",
    "image pending",
    "画像添付",
    "画像未添付",
)

SLIDE_WIDTH = Inches(13.333)
SLIDE_HEIGHT = Inches(7.5)

C_BG = RGBColor(0xFF, 0xFF, 0xFF)          # Pure white slide background
C_SURFACE = RGBColor(0xF8, 0xFA, 0xFC)     # Subtle light slate card fill
C_SURFACE_ALT = RGBColor(0xF1, 0xF5, 0xF9) # Slightly darker header strip
C_ACCENT_SOFT = RGBColor(0xEF, 0xF6, 0xFF) # Soft blue badge fill
C_PRIMARY = RGBColor(0x1E, 0x3A, 0x8A)     # Deep navy/indigo accent
C_BLUE = RGBColor(0x25, 0x63, 0xEB)        # Bright blue highlight
C_TEXT = RGBColor(0x0F, 0x17, 0x2A)        # Primary dark slate text
C_TEXT_SUB = RGBColor(0x47, 0x55, 0x69)    # Secondary slate text
C_TEXT_MUTED = RGBColor(0x94, 0xA3, 0xB8)  # Muted caption / footer text
C_BORDER = RGBColor(0xCB, 0xD5, 0xE1)      # Card border
C_BORDER_LIGHT = RGBColor(0xE2, 0xE8, 0xF0)# Hairline divider
C_WHITE = RGBColor(0xFF, 0xFF, 0xFF)

SUPPORTED_IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".bmp"}
SINGLE_IMG_RE = re.compile(r"^0*(\d+)$")
MULTI_IMG_RE = re.compile(r"^0*(\d+)[-_]0*(\d+)(?:[-_].*)?$")


# ---------------------------------------------------------------------------
# Data Models
# ---------------------------------------------------------------------------

@dataclass
class CutItem:
    cut_num: int
    cut_label: str
    timecode: str
    section: str
    sketch_note: str
    shot_size: str
    camera_work: str
    direction: str


@dataclass
class ChecklistItem:
    label: str
    detail: str


@dataclass
class StoryboardDoc:
    title: str
    lang: str = "ko"
    subtitle: str = "댄스 퍼포먼스 촬영 스토리보드"
    doc_date: str = field(default_factory=lambda: date.today().isoformat())
    version: str = "v1.0"
    runtime: str = ""
    cuts: List[CutItem] = field(default_factory=list)
    checklist: List[ChecklistItem] = field(default_factory=list)


# ---------------------------------------------------------------------------
# Markdown Parsing
# ---------------------------------------------------------------------------

def _strip_md(text: str) -> str:
    text = text.strip()
    text = re.sub(r"`([^`]*)`", r"\1", text)
    text = re.sub(r"\*\*([^*]+)\*\*", r"\1", text)
    text = re.sub(r"\*([^*]+)\*", r"\1", text)
    text = re.sub(r"\s+", " ", text).strip()
    return text


def _split_br_lines(cell: str) -> List[str]:
    parts = re.split(r"<br\s*/?>", cell, flags=re.IGNORECASE)
    cleaned = [_strip_md(p) for p in parts]
    return [c for c in cleaned if c]


def _parse_frontmatter(text: str) -> Tuple[Dict[str, str], str]:
    meta: Dict[str, str] = {}
    if text.startswith("---"):
        m = re.match(r"^---\s*\r?\n(.*?)\r?\n---\s*\r?\n", text, flags=re.DOTALL)
        if m:
            raw_meta = m.group(1)
            body = text[m.end():]
            for line in raw_meta.splitlines():
                if ":" in line:
                    k, v = line.split(":", 1)
                    meta[k.strip().lower()] = v.strip().strip('"').strip("'")
            return meta, body
    return meta, text


def _infer_lang_from_path(md_path: Path) -> Optional[str]:
    name = md_path.name.lower()
    for lang in SUPPORTED_LANGS:
        if name in {f"storyboard.{lang}.md", f"storyboard_{lang}.md"}:
            return lang
    return None


def parse_storyboard_md(
    md_path: Path, fallback_title: str, forced_lang: Optional[str] = None
) -> StoryboardDoc:
    raw = md_path.read_text(encoding="utf-8")
    meta, body = _parse_frontmatter(raw)

    lang = (forced_lang or meta.get("lang") or _infer_lang_from_path(md_path) or "ko").lower()
    if lang not in LOCALE:
        lang = "ko"
    loc = LOCALE[lang]

    title = meta.get("title", "")
    if not title:
        h1 = re.search(r"^#\s+(.+)$", body, flags=re.MULTILINE)
        title = _strip_md(h1.group(1)) if h1 else fallback_title

    doc = StoryboardDoc(
        title=title,
        lang=lang,
        subtitle=meta.get("subtitle", loc["default_subtitle"]),
        doc_date=meta.get("date", date.today().isoformat()),
        version=meta.get("version", "v1.0"),
        runtime=meta.get("runtime", ""),
    )

    lines = body.splitlines()
    in_checklist = False

    for line in lines:
        stripped = line.strip()

        # Detect checklist section heading (KO / EN / JA)
        if re.match(r"^#{2,4}\s+.*(체크리스트|checklist|チェックリスト)", stripped, flags=re.IGNORECASE):
            in_checklist = True
            continue
        if in_checklist and re.match(r"^#{1,4}\s+", stripped):
            in_checklist = False

        if in_checklist:
            bullet = re.match(r"^[-*]\s+(.+)$", stripped)
            if bullet:
                item_raw = bullet.group(1).strip()
                bold_prefix = re.match(r"^\*\*([^*]+)\*\*\s*(.*)$", item_raw)
                if bold_prefix:
                    lbl = _strip_md(bold_prefix.group(1)).rstrip(":：")
                    det = _strip_md(bold_prefix.group(2)).lstrip(":：").strip()
                elif ":" in item_raw or "：" in item_raw:
                    sep = "：" if "：" in item_raw and (":" not in item_raw or item_raw.index("：") < item_raw.index(":")) else ":"
                    lbl, det = item_raw.split(sep, 1)
                    lbl, det = _strip_md(lbl), _strip_md(det)
                else:
                    lbl, det = "", _strip_md(item_raw)
                doc.checklist.append(ChecklistItem(label=lbl, detail=det))
            continue

        # Parse markdown table rows
        if stripped.startswith("|") and stripped.endswith("|"):
            cells = [c.strip() for c in stripped.strip("|").split("|")]
            if len(cells) < 5:
                continue
            # Skip header & separator rows
            if all(re.match(r"^:?-{2,}:?$", c.replace(" ", "")) for c in cells):
                continue
            first_clean = _strip_md(cells[0])
            if first_clean in {"컷", "Cut", "CUT", "No", "번호", "カット", "#"}:
                continue

            num_match = re.search(r"(\d+)", first_clean)
            if not num_match:
                continue
            cut_num = int(num_match.group(1))
            cut_label = f"#{cut_num:02d}"

            tc_lines = _split_br_lines(cells[1])
            timecode = tc_lines[0] if tc_lines else ""
            section = " ".join(tc_lines[1:]) if len(tc_lines) > 1 else ""
            section = section.strip("()（） ")

            sketch_note = _strip_md(cells[2])

            cam_lines = _split_br_lines(cells[3])
            shot_size = cam_lines[0] if cam_lines else ""
            camera_work = " / ".join(cam_lines[1:]) if len(cam_lines) > 1 else ""

            direction = " ".join(_split_br_lines(cells[4]))

            doc.cuts.append(
                CutItem(
                    cut_num=cut_num,
                    cut_label=cut_label,
                    timecode=timecode,
                    section=section,
                    sketch_note=sketch_note,
                    shot_size=shot_size,
                    camera_work=camera_work,
                    direction=direction,
                )
            )

    # Infer runtime from last cut timecode if not specified in frontmatter
    if not doc.runtime and doc.cuts:
        last_tc = doc.cuts[-1].timecode
        if "-" in last_tc:
            doc.runtime = last_tc.split("-")[-1].strip()
        else:
            doc.runtime = last_tc

    return doc


# ---------------------------------------------------------------------------
# Image Scanning & Optimization
# ---------------------------------------------------------------------------

def scan_cut_images(images_dir: Path) -> Tuple[Dict[int, List[Path]], List[Path]]:
    """
    Scan images_dir and map cut_num -> sorted list of image paths.
    Supports:
      - Single image: 1.png, 01.jpg
      - Multi image:  1-1.png, 1-2.png, 01-1.png, 01_2_end.jpg
    Returns:
      (mapping, unmatched_files)
    """
    grouped: Dict[int, List[Tuple[int, str, Path]]] = {}
    unmatched: List[Path] = []

    if not images_dir.exists():
        return {}, []

    for path in sorted(images_dir.iterdir()):
        if not path.is_file():
            continue
        if path.name.startswith("."):
            continue
        if path.suffix.lower() not in SUPPORTED_IMAGE_EXTS:
            continue

        stem = path.stem.strip()
        m_single = SINGLE_IMG_RE.match(stem)
        if m_single:
            cut_num = int(m_single.group(1))
            grouped.setdefault(cut_num, []).append((0, stem.lower(), path))
            continue

        m_multi = MULTI_IMG_RE.match(stem)
        if m_multi:
            cut_num = int(m_multi.group(1))
            seq_num = int(m_multi.group(2))
            grouped.setdefault(cut_num, []).append((seq_num, stem.lower(), path))
            continue

        unmatched.append(path)

    result: Dict[int, List[Path]] = {}
    for cut_num, items in grouped.items():
        items.sort(key=lambda t: (t[0], t[1]))
        result[cut_num] = [t[2] for t in items]

    return result, unmatched


def load_optimized_image(img_path: Path, max_dim: int = 1600) -> Tuple[io.BytesIO, int, int]:
    """
    Load an image with EXIF auto-rotation, resize if huge, and return an in-memory stream + (w, h).
    """
    with Image.open(img_path) as im:
        im = ImageOps.exif_transpose(im)
        w, h = im.size
        if max(w, h) > max_dim:
            im.thumbnail((max_dim, max_dim), Image.Resampling.LANCZOS)
            w, h = im.size

        buf = io.BytesIO()
        ext = img_path.suffix.lower()
        if ext in {".jpg", ".jpeg"}:
            if im.mode not in ("RGB", "L"):
                im = im.convert("RGB")
            im.save(buf, format="JPEG", quality=88, optimize=True)
        else:
            # Save PNG (handles transparency and converts WEBP/BMP cleanly for python-pptx)
            if im.mode not in ("RGB", "RGBA"):
                im = im.convert("RGBA")
            im.save(buf, format="PNG", optimize=True)
        buf.seek(0)
        return buf, w, h


# ---------------------------------------------------------------------------
# Slide Helper Primitives
# ---------------------------------------------------------------------------

def _set_bg(slide, color: RGBColor = C_BG) -> None:
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def _add_rect(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    fill_color: Optional[RGBColor] = None,
    line_color: Optional[RGBColor] = None,
    line_width_pt: float = 1.0,
    rounded: bool = False,
    dashed: bool = False,
):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shape = slide.shapes.add_shape(
        shape_type, Inches(left), Inches(top), Inches(width), Inches(height)
    )
    if rounded:
        shape.adjustments[0] = 0.06
    if fill_color is not None:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_color
    else:
        shape.fill.background()

    if line_color is not None:
        shape.line.color.rgb = line_color
        shape.line.width = Pt(line_width_pt)
        if dashed:
            shape.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    else:
        shape.line.fill.background()
    return shape


def _add_textbox(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    text: str,
    font_name: str = "Malgun Gothic",
    font_size: float = 12,
    bold: bool = False,
    color: RGBColor = C_TEXT,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    valign: MSO_ANCHOR = MSO_ANCHOR.TOP,
    margin: Tuple[float, float, float, float] = (0.04, 0.04, 0.04, 0.04),
):
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(margin[0])
    tf.margin_right = Inches(margin[1])
    tf.margin_top = Inches(margin[2])
    tf.margin_bottom = Inches(margin[3])

    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.name = font_name
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.color.rgb = color
    return tb


def _add_contained_image(
    slide,
    img_path: Path,
    box_left: float,
    box_top: float,
    box_w: float,
    box_h: float,
    padding: float = 0.08,
) -> None:
    stream, img_w, img_h = load_optimized_image(img_path)
    avail_w = max(0.2, box_w - padding * 2)
    avail_h = max(0.2, box_h - padding * 2)

    img_ratio = img_w / img_h
    box_ratio = avail_w / avail_h

    if img_ratio > box_ratio:
        draw_w = avail_w
        draw_h = avail_w / img_ratio
    else:
        draw_h = avail_h
        draw_w = avail_h * img_ratio

    draw_left = box_left + (box_w - draw_w) / 2.0
    draw_top = box_top + (box_h - draw_h) / 2.0

    slide.shapes.add_picture(
        stream, Inches(draw_left), Inches(draw_top), width=Inches(draw_w), height=Inches(draw_h)
    )


# ---------------------------------------------------------------------------
# Slide Builders
# ---------------------------------------------------------------------------

def build_cover_slide(prs: Presentation, doc: StoryboardDoc, img_map: Dict[int, List[Path]]) -> None:
    loc = LOCALE[doc.lang]
    font = loc["font"]

    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_bg(slide, C_BG)

    # Left vertical accent bar
    _add_rect(slide, 0.0, 0.0, 0.22, 7.5, fill_color=C_PRIMARY)

    # Top category badge + Language pill
    badge = _add_rect(slide, 0.85, 0.72, 3.55, 0.40, fill_color=C_ACCENT_SOFT, line_color=C_BORDER, rounded=True)
    badge.adjustments[0] = 0.45
    _add_textbox(
        slide, 0.85, 0.72, 3.55, 0.40,
        "DANCE PERFORMANCE STORYBOARD",
        font_name=font, font_size=10.5, bold=True, color=C_BLUE,
        align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
    )

    lang_pill = _add_rect(slide, 4.55, 0.72, 0.88, 0.40, fill_color=C_PRIMARY, rounded=True)
    lang_pill.adjustments[0] = 0.45
    _add_textbox(
        slide, 4.55, 0.72, 0.88, 0.40,
        doc.lang.upper(),
        font_name=font, font_size=10.5, bold=True, color=C_WHITE,
        align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
    )

    # Main Title & Subtitle
    _add_textbox(
        slide, 0.85, 1.35, 11.6, 1.05,
        doc.title,
        font_name=font, font_size=36, bold=True, color=C_TEXT,
    )
    _add_textbox(
        slide, 0.85, 2.30, 11.6, 0.55,
        doc.subtitle,
        font_name=font, font_size=17, bold=False, color=C_TEXT_SUB,
    )

    # Divider
    _add_rect(slide, 0.85, 3.00, 11.65, 0.02, fill_color=C_BORDER_LIGHT)

    # 4 Metadata Cards
    attached_cuts = sum(1 for c in doc.cuts if c.cut_num in img_map)
    total_images = sum(len(img_map.get(c.cut_num, [])) for c in doc.cuts)
    cards = [
        ("TOTAL CUTS", loc["cuts_count"].format(n=len(doc.cuts))),
        ("RUNTIME", doc.runtime or "-"),
        (
            "IMAGES ATTACHED",
            loc["images_attached"].format(attached=attached_cuts, total=len(doc.cuts), imgs=total_images),
        ),
        ("VERSION / DATE", f"{doc.version}  ·  {doc.doc_date}"),
    ]
    card_w = 2.75
    card_gap = 0.215
    for idx, (label, val) in enumerate(cards):
        cx = 0.85 + idx * (card_w + card_gap)
        _add_rect(slide, cx, 3.28, card_w, 1.05, fill_color=C_SURFACE, line_color=C_BORDER, rounded=True)
        _add_textbox(
            slide, cx + 0.16, 3.40, card_w - 0.32, 0.28,
            label, font_name=font, font_size=9.5, bold=True, color=C_BLUE,
        )
        val_size = 13.5 if len(val) > 18 else 14.5
        _add_textbox(
            slide, cx + 0.16, 3.72, card_w - 0.32, 0.48,
            val, font_name=font, font_size=val_size, bold=True, color=C_TEXT,
        )

    # Compact Cut Overview Box
    _add_rect(slide, 0.85, 4.62, 11.65, 2.15, fill_color=C_SURFACE, line_color=C_BORDER_LIGHT, rounded=True)
    _add_textbox(
        slide, 1.05, 4.74, 11.2, 0.32,
        loc["cut_overview_header"],
        font_name=font, font_size=10, bold=True, color=C_PRIMARY,
    )

    # Display up to 24 cuts across 3 columns cleanly
    cols = 3
    max_items = 24
    shown_cuts = doc.cuts[:max_items]
    rows_per_col = max(1, (len(shown_cuts) + cols - 1) // cols)
    col_w = 3.62
    for c_idx in range(cols):
        chunk = shown_cuts[c_idx * rows_per_col : (c_idx + 1) * rows_per_col]
        if not chunk:
            continue
        lines_txt = []
        for c in chunk:
            sec = f" {c.section}" if c.section else ""
            lines_txt.append(f"{c.cut_label}  {c.timecode}{sec}")
        if c_idx == cols - 1 and len(doc.cuts) > max_items:
            lines_txt.append(loc["more_cuts"].format(rem=len(doc.cuts) - max_items))
        _add_textbox(
            slide,
            1.05 + c_idx * (col_w + 0.16),
            5.08,
            col_w,
            1.60,
            "\n".join(lines_txt),
            font_name=font,
            font_size=8.6,
            color=C_TEXT_SUB,
            margin=(0.02, 0.02, 0.02, 0.02),
        )

    # Footer
    _add_textbox(
        slide, 0.85, 7.05, 11.65, 0.28,
        f"OnBeat Storyboard Studio ({doc.lang.upper()})  |  1 Cut per Slide  ·  Light Mode (Print Ready)",
        font_name=font, font_size=9, color=C_TEXT_MUTED, align=PP_ALIGN.RIGHT,
    )


def _render_visual_area(slide, doc: StoryboardDoc, cut: CutItem, images: List[Path]) -> None:
    loc = LOCALE[doc.lang]
    font = loc["font"]
    area_x, area_y, area_w, area_h = 0.55, 1.18, 12.233, 4.10

    if not images:
        # Clean centered 16:9 placeholder frame
        ph_w = 7.28
        ph_h = 4.08
        ph_x = area_x + (area_w - ph_w) / 2.0
        _add_rect(
            slide, ph_x, area_y, ph_w, ph_h,
            fill_color=C_SURFACE, line_color=C_BORDER, line_width_pt=1.5,
            rounded=True, dashed=True,
        )
        _add_textbox(
            slide, ph_x + 0.4, area_y + 1.22, ph_w - 0.8, 0.34,
            "SCREEN SKETCH / CAPTURE FRAME",
            font_name=font, font_size=10.5, bold=True, color=C_TEXT_MUTED, align=PP_ALIGN.CENTER,
        )
        _add_textbox(
            slide, ph_x + 0.4, area_y + 1.60, ph_w - 0.8, 0.48,
            loc["waiting_title"],
            font_name=font, font_size=18, bold=True, color=C_TEXT_SUB, align=PP_ALIGN.CENTER,
        )
        hint = loc["waiting_hint"].format(n=cut.cut_num)
        _add_textbox(
            slide, ph_x + 0.4, area_y + 2.16, ph_w - 0.8, 0.40,
            hint,
            font_name=font, font_size=11.5, color=C_BLUE, align=PP_ALIGN.CENTER,
        )
        lower_note = cut.sketch_note.lower()
        if cut.sketch_note and not any(tok in lower_note for tok in PLACEHOLDER_SKIP_TOKENS):
            _add_textbox(
                slide, ph_x + 0.4, area_y + 2.66, ph_w - 0.8, 0.55,
                f"{loc['memo_prefix']}{cut.sketch_note}",
                font_name=font, font_size=10, color=C_TEXT_MUTED, align=PP_ALIGN.CENTER,
            )
        return

    if len(images) == 1:
        frame_w = 9.20
        frame_x = area_x + (area_w - frame_w) / 2.0
        _add_rect(
            slide, frame_x, area_y, frame_w, area_h,
            fill_color=C_SURFACE, line_color=C_BORDER, line_width_pt=1.0, rounded=True,
        )
        # Subtle top header strip inside card
        _add_rect(
            slide, frame_x + 0.02, area_y + 0.02, frame_w - 0.04, 0.32,
            fill_color=C_SURFACE_ALT, line_color=None,
        )
        _add_textbox(
            slide, frame_x + 0.14, area_y + 0.04, frame_w - 0.28, 0.28,
            f"FRAME 1  ·  {images[0].name}",
            font_name=font, font_size=9.5, bold=True, color=C_TEXT_SUB, valign=MSO_ANCHOR.MIDDLE,
        )
        _add_contained_image(
            slide, images[0],
            frame_x + 0.06, area_y + 0.36, frame_w - 0.12, area_h - 0.42,
            padding=0.06,
        )
        return

    if len(images) == 2:
        card_w = 5.80
        arrow_gap = area_w - (card_w * 2)  # ~0.633"
        positions = [area_x, area_x + card_w + arrow_gap]

        for idx, (cx, img_path) in enumerate(zip(positions, images), start=1):
            _add_rect(
                slide, cx, area_y, card_w, area_h,
                fill_color=C_SURFACE, line_color=C_BORDER, line_width_pt=1.0, rounded=True,
            )
            _add_rect(
                slide, cx + 0.02, area_y + 0.02, card_w - 0.04, 0.34,
                fill_color=C_SURFACE_ALT, line_color=None,
            )
            _add_textbox(
                slide, cx + 0.14, area_y + 0.04, card_w - 0.28, 0.30,
                f"FRAME {idx}  ·  {img_path.name}",
                font_name=font, font_size=9.5, bold=True, color=C_PRIMARY if idx == 1 else C_BLUE,
                valign=MSO_ANCHOR.MIDDLE,
            )
            _add_contained_image(
                slide, img_path,
                cx + 0.06, area_y + 0.38, card_w - 0.12, area_h - 0.44,
                padding=0.06,
            )

        # Sequence arrow between Frame 1 -> Frame 2
        arrow_x = area_x + card_w
        _add_textbox(
            slide, arrow_x, area_y + (area_h / 2.0) - 0.25, arrow_gap, 0.50,
            "→",
            font_name=font, font_size=22, bold=True, color=C_BLUE,
            align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
        )
        return

    # 3 or 4 images: 2x2 grid
    shown = images[:4]
    gap_x, gap_y = 0.22, 0.14
    cell_w = (area_w - gap_x) / 2.0
    cell_h = (area_h - gap_y) / 2.0
    for idx, img_path in enumerate(shown):
        row = idx // 2
        col = idx % 2
        cx = area_x + col * (cell_w + gap_x)
        cy = area_y + row * (cell_h + gap_y)
        _add_rect(
            slide, cx, cy, cell_w, cell_h,
            fill_color=C_SURFACE, line_color=C_BORDER, line_width_pt=1.0, rounded=True,
        )
        _add_rect(
            slide, cx + 0.02, cy + 0.02, cell_w - 0.04, 0.26,
            fill_color=C_SURFACE_ALT, line_color=None,
        )
        _add_textbox(
            slide, cx + 0.10, cy + 0.02, cell_w - 0.20, 0.26,
            f"FRAME {idx + 1}  ·  {img_path.name}",
            font_name=font, font_size=8.5, bold=True, color=C_TEXT_SUB, valign=MSO_ANCHOR.MIDDLE,
        )
        _add_contained_image(
            slide, img_path,
            cx + 0.04, cy + 0.28, cell_w - 0.08, cell_h - 0.32,
            padding=0.04,
        )


def build_cut_slide(
    prs: Presentation,
    doc: StoryboardDoc,
    cut: CutItem,
    index: int,
    total: int,
    images: List[Path],
) -> None:
    loc = LOCALE[doc.lang]
    font = loc["font"]

    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_bg(slide, C_BG)

    # --- Header Bar ---
    badge = _add_rect(slide, 0.55, 0.36, 1.48, 0.52, fill_color=C_PRIMARY, rounded=True)
    badge.adjustments[0] = 0.25
    _add_textbox(
        slide, 0.55, 0.36, 1.48, 0.52,
        f"CUT {cut.cut_label}",
        font_name=font, font_size=14.5, bold=True, color=C_WHITE,
        align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
    )

    # Section title
    section_title = cut.section if cut.section else f"Cut {cut.cut_label}"
    sec_font = 18.5 if len(section_title) <= 28 else 16.0
    _add_textbox(
        slide, 2.18, 0.36, 6.20, 0.52,
        section_title,
        font_name=font, font_size=sec_font, bold=True, color=C_TEXT,
        valign=MSO_ANCHOR.MIDDLE,
    )

    # Timecode Pill
    tc_pill = _add_rect(
        slide, 8.55, 0.38, 2.75, 0.48,
        fill_color=C_ACCENT_SOFT, line_color=C_BLUE, line_width_pt=1.0, rounded=True,
    )
    tc_pill.adjustments[0] = 0.35
    _add_textbox(
        slide, 8.55, 0.38, 2.75, 0.48,
        f"TC  {cut.timecode}",
        font_name=font, font_size=13.5, bold=True, color=C_BLUE,
        align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
    )

    # Progress Counter
    _add_textbox(
        slide, 11.42, 0.38, 1.36, 0.48,
        f"{index:02d} / {total:02d}",
        font_name=font, font_size=13, bold=True, color=C_TEXT_MUTED,
        align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE,
    )

    # Header Divider
    _add_rect(slide, 0.55, 1.02, 12.233, 0.02, fill_color=C_BORDER_LIGHT)

    # --- Visual Frame Area ---
    _render_visual_area(slide, doc, cut, images)

    # --- Bottom Direction Panel ---
    panel_y = 5.44
    panel_h = 1.68

    # Left Card: Shot Size + Camera Work
    left_w = 4.30
    _add_rect(
        slide, 0.55, panel_y, left_w, panel_h,
        fill_color=C_SURFACE, line_color=C_BORDER, line_width_pt=1.0, rounded=True,
    )
    _add_textbox(
        slide, 0.72, panel_y + 0.10, left_w - 0.34, 0.24,
        "SHOT SIZE",
        font_name=font, font_size=8.8, bold=True, color=C_BLUE,
    )
    shot_limit = 28 if doc.lang == "en" else 22
    shot_font = 13.0 if len(cut.shot_size) <= shot_limit else 11.0
    _add_textbox(
        slide, 0.72, panel_y + 0.32, left_w - 0.34, 0.44,
        cut.shot_size or "-",
        font_name=font, font_size=shot_font, bold=True, color=C_TEXT,
    )
    _add_rect(slide, 0.72, panel_y + 0.82, left_w - 0.34, 0.015, fill_color=C_BORDER_LIGHT)
    _add_textbox(
        slide, 0.72, panel_y + 0.90, left_w - 0.34, 0.24,
        "CAMERA WORK",
        font_name=font, font_size=8.8, bold=True, color=C_BLUE,
    )
    cam_limit = 38 if doc.lang == "en" else 30
    cam_font = 11.5 if len(cut.camera_work) <= cam_limit else 10.0
    _add_textbox(
        slide, 0.72, panel_y + 1.12, left_w - 0.34, 0.48,
        cut.camera_work or "-",
        font_name=font, font_size=cam_font, bold=False, color=C_TEXT,
    )

    # Right Card: Directing & Filming Notes
    right_x = 5.03
    right_w = 7.753
    _add_rect(
        slide, right_x, panel_y, right_w, panel_h,
        fill_color=C_BG, line_color=C_BORDER, line_width_pt=1.0, rounded=True,
    )
    _add_textbox(
        slide, right_x + 0.20, panel_y + 0.12, right_w - 0.40, 0.26,
        loc["direction_header"],
        font_name=font, font_size=9.5, bold=True, color=C_PRIMARY,
    )
    dir_len = len(cut.direction)
    if doc.lang == "en":
        dir_font = 12.5 if dir_len <= 135 else (11.0 if dir_len <= 210 else 9.8)
    else:
        dir_font = 13.0 if dir_len <= 85 else (11.5 if dir_len <= 130 else 10.2)
    _add_textbox(
        slide, right_x + 0.20, panel_y + 0.42, right_w - 0.40, panel_h - 0.52,
        cut.direction or "-",
        font_name=font, font_size=dir_font, bold=False, color=C_TEXT,
    )

    # Footer
    _add_textbox(
        slide, 0.55, 7.20, 6.0, 0.22,
        doc.title,
        font_name=font, font_size=8.5, color=C_TEXT_MUTED,
    )
    _add_textbox(
        slide, 6.78, 7.20, 6.0, 0.22,
        f"OnBeat Storyboard ({doc.lang.upper()})  |  {cut.cut_label}  ({cut.timecode})",
        font_name=font, font_size=8.5, color=C_TEXT_MUTED, align=PP_ALIGN.RIGHT,
    )


def build_checklist_slide(prs: Presentation, doc: StoryboardDoc) -> None:
    if not doc.checklist:
        return

    loc = LOCALE[doc.lang]
    font = loc["font"]

    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_bg(slide, C_BG)

    # Header
    badge = _add_rect(slide, 0.55, 0.36, 1.75, 0.52, fill_color=C_PRIMARY, rounded=True)
    badge.adjustments[0] = 0.25
    _add_textbox(
        slide, 0.55, 0.36, 1.75, 0.52,
        "CHECKLIST",
        font_name=font, font_size=13.5, bold=True, color=C_WHITE,
        align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
    )
    _add_textbox(
        slide, 2.45, 0.36, 9.5, 0.52,
        loc["checklist_title"],
        font_name=font, font_size=18.5, bold=True, color=C_TEXT,
        valign=MSO_ANCHOR.MIDDLE,
    )
    _add_rect(slide, 0.55, 1.02, 12.233, 0.02, fill_color=C_BORDER_LIGHT)

    # Checklist Cards
    y = 1.28
    item_h = min(1.30, max(0.85, 3.80 / max(1, len(doc.checklist))))
    for item in doc.checklist:
        _add_rect(
            slide, 0.55, y, 12.233, item_h,
            fill_color=C_SURFACE, line_color=C_BORDER, line_width_pt=1.0, rounded=True,
        )
        # Checkbox square for printing
        _add_rect(
            slide, 0.80, y + (item_h - 0.30) / 2.0, 0.30, 0.30,
            fill_color=C_WHITE, line_color=C_PRIMARY, line_width_pt=1.5, rounded=False,
        )
        if item.label:
            _add_textbox(
                slide, 1.30, y + 0.14, 11.2, 0.32,
                item.label,
                font_name=font, font_size=12.5, bold=True, color=C_PRIMARY,
            )
            detail_font = 11.2 if doc.lang == "en" else 11.8
            _add_textbox(
                slide, 1.30, y + 0.46, 11.2, item_h - 0.54,
                item.detail,
                font_name=font, font_size=detail_font, color=C_TEXT,
            )
        else:
            _add_textbox(
                slide, 1.30, y + 0.16, 11.2, item_h - 0.32,
                item.detail,
                font_name=font, font_size=12.0, color=C_TEXT, valign=MSO_ANCHOR.MIDDLE,
            )
        y += item_h + 0.18

    # Handwritten On-Set Notes Box at bottom if room remains
    notes_top = max(y + 0.15, 5.10)
    notes_h = 7.05 - notes_top
    if notes_h >= 1.10:
        _add_rect(
            slide, 0.55, notes_top, 12.233, notes_h,
            fill_color=C_BG, line_color=C_BORDER, line_width_pt=1.0, rounded=True, dashed=True,
        )
        _add_textbox(
            slide, 0.78, notes_top + 0.12, 6.0, 0.30,
            loc["onset_notes"],
            font_name=font, font_size=9.5, bold=True, color=C_TEXT_MUTED,
        )

    # Footer
    _add_textbox(
        slide, 0.55, 7.20, 6.0, 0.22,
        doc.title,
        font_name=font, font_size=8.5, color=C_TEXT_MUTED,
    )
    _add_textbox(
        slide, 6.78, 7.20, 6.0, 0.22,
        f"{loc['footer_checklist']} ({doc.lang.upper()})",
        font_name=font, font_size=8.5, color=C_TEXT_MUTED, align=PP_ALIGN.RIGHT,
    )


# ---------------------------------------------------------------------------
# Discovery & Main Entrypoint
# ---------------------------------------------------------------------------

def discover_storyboard_files(project_dir: Path, lang_filter: str = "all") -> List[Tuple[str, Path, Path]]:
    """
    Find storyboard markdown files in project_dir.
    Returns list of (lang, md_path, default_output_path).
    Supports:
      - Multilingual: storyboard.ko.md, storyboard.en.md, storyboard.ja.md
        (also storyboard_ko.md, storyboard_en.md, storyboard_ja.md)
      - Legacy single-file: storyboard.md
    """
    targets: List[Tuple[str, Path, Path]] = []
    langs_to_check = SUPPORTED_LANGS if lang_filter == "all" else (lang_filter,)

    for lang in langs_to_check:
        candidates = [
            project_dir / f"storyboard.{lang}.md",
            project_dir / f"storyboard_{lang}.md",
        ]
        found = next((p for p in candidates if p.exists()), None)
        if found:
            targets.append((lang, found, project_dir / "output" / f"storyboard_{lang}.pptx"))

    if not targets:
        legacy_md = project_dir / "storyboard.md"
        if legacy_md.exists():
            inferred = "ko" if lang_filter == "all" else lang_filter
            out_name = "storyboard.pptx" if lang_filter == "all" else f"storyboard_{inferred}.pptx"
            targets.append((inferred, legacy_md, project_dir / "output" / out_name))

    return targets


def build_single_pptx(
    project_dir: Path,
    md_path: Path,
    out_path: Path,
    forced_lang: Optional[str] = None,
) -> int:
    images_dir = project_dir / "images"
    out_path.parent.mkdir(parents=True, exist_ok=True)

    doc = parse_storyboard_md(md_path, fallback_title=project_dir.name, forced_lang=forced_lang)
    if not doc.cuts:
        print(f"[ERROR] No cuts parsed from {md_path}", file=sys.stderr)
        return 1

    img_map, unmatched = scan_cut_images(images_dir)

    prs = Presentation()
    prs.slide_width = SLIDE_WIDTH
    prs.slide_height = SLIDE_HEIGHT

    build_cover_slide(prs, doc, img_map)
    for idx, cut in enumerate(doc.cuts, start=1):
        cut_imgs = img_map.get(cut.cut_num, [])
        if len(cut_imgs) > 4:
            print(
                f"[WARN] Cut {cut.cut_label} has {len(cut_imgs)} images; placing first 4 only."
            )
        build_cut_slide(prs, doc, cut, idx, len(doc.cuts), cut_imgs)

    build_checklist_slide(prs, doc)
    prs.save(str(out_path))

    # Summary Report
    single_cnt = sum(1 for c in doc.cuts if len(img_map.get(c.cut_num, [])) == 1)
    multi_cnt = sum(1 for c in doc.cuts if len(img_map.get(c.cut_num, [])) >= 2)
    missing_cuts = [c.cut_label for c in doc.cuts if c.cut_num not in img_map]
    extra_cut_nums = sorted(set(img_map.keys()) - {c.cut_num for c in doc.cuts})
    size_kb = out_path.stat().st_size / 1024.0

    print("=" * 60)
    print(f"Project   : {doc.title} [{doc.lang.upper()}]")
    print(f"Source    : {md_path.name}")
    print(f"Output    : {out_path} ({size_kb:.1f} KB)")
    print(f"Slides    : {len(prs.slides)} (Cover 1 + Cuts {len(doc.cuts)} + Checklist {1 if doc.checklist else 0})")
    print(f"Images    : 1-image cuts={single_cnt}, multi-image cuts={multi_cnt}, placeholders={len(missing_cuts)}")
    if missing_cuts:
        print(f"Missing   : {', '.join(missing_cuts)}")
    if extra_cut_nums:
        print(f"[WARN] Images for non-existent cut numbers: {extra_cut_nums}")
    if unmatched:
        print(f"[WARN] Unmatched image filenames in {images_dir}: {[p.name for p in unmatched]}")
    print("=" * 60)
    return 0


def build_storyboard_pptx(
    project_dir: Path,
    lang: str = "all",
    output_path: Optional[Path] = None,
) -> int:
    targets = discover_storyboard_files(project_dir, lang_filter=lang)
    if not targets:
        print(
            f"[ERROR] No storyboard markdown files found in: {project_dir} "
            f"(expected storyboard.ko.md / storyboard.en.md / storyboard.ja.md or storyboard.md)",
            file=sys.stderr,
        )
        return 1

    if output_path and len(targets) > 1:
        print("[ERROR] --output can only be used when building a single language (--lang ko|en|ja).", file=sys.stderr)
        return 1

    rc = 0
    for target_lang, md_path, default_out in targets:
        out_path = output_path or default_out
        res = build_single_pptx(project_dir, md_path, out_path, forced_lang=target_lang)
        if res != 0:
            rc = res
    return rc


def main() -> int:
    parser = argparse.ArgumentParser(description="Build 16:9 Light-Mode Dance Storyboard PPTX (KO / EN / JA)")
    parser.add_argument("project_dir", type=Path, help="Path to project directory containing storyboard markdown files")
    parser.add_argument(
        "--lang",
        choices=("all", "ko", "en", "ja"),
        default="all",
        help="Language version to build (default: all available versions)",
    )
    parser.add_argument("--output", "-o", type=Path, default=None, help="Optional custom output .pptx path (single lang)")
    args = parser.parse_args()
    return build_storyboard_pptx(
        args.project_dir.resolve(),
        lang=args.lang,
        output_path=args.output.resolve() if args.output else None,
    )


if __name__ == "__main__":
    raise SystemExit(main())
