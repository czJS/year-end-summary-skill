#!/usr/bin/env python3
"""16:9 原生可编辑 PPTX 生成器。

仅使用 Python 标准库与 python-pptx。

用法:
  python3 scripts/build_pptx.py <input.json> <output.pptx> --theme <1|2|3|tech|exec|soe|大厂|咨询|国企>
"""

from __future__ import annotations

import argparse
import json
import math
import re
import sys
from dataclasses import dataclass
from pathlib import Path

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_MARKER_STYLE, XL_TICK_MARK
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

FONT = "微软雅黑"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
RPR_TAGS = {qn("a:defRPr"), qn("a:rPr"), qn("a:endParaRPr")}

SLIDE_W = 13.333
SLIDE_H = 7.5
CONTENT_LEFT = 0.6
CONTENT_WIDTH = SLIDE_W - 1.2
CONTENT_BOTTOM = 7.02

ALIGN = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}
ANCHOR = {"top": "t", "middle": "ctr", "bottom": "b"}


@dataclass(frozen=True)
class Theme:
    key: str
    bg: str
    primary: str
    accent: str
    gold: str
    card: str
    tag: str
    ink: str
    muted: str
    border: str
    rounded: bool
    top_band: bool
    closing: str
    deep: str
    header: str
    tag_border: str
    faint: str
    panel: str


THEMES = {
    "tech": Theme(
        key="tech",
        bg="FFFFFF",
        primary="2563EB",
        accent="2563EB",
        gold="2563EB",
        card="F8FAFC",
        tag="EFF6FF",
        ink="111827",
        muted="475569",
        border="E2E8F0",
        rounded=True,
        top_band=False,
        closing="感谢聆听",
        deep="1D4ED8",
        header="1E293B",
        tag_border="BFDBFE",
        faint="64748B",
        panel="F3F6FB",
    ),
    "exec": Theme(
        key="exec",
        bg="FFFFFF",
        primary="1B365D",
        accent="2B5B84",
        gold="2B5B84",
        card="F8FAFC",
        tag="EEF2F6",
        ink="0F172A",
        muted="475569",
        border="CBD5E1",
        rounded=False,
        top_band=False,
        closing="感谢聆听",
        deep="2B5B84",
        header="1B365D",
        tag_border="CBD5E1",
        faint="475569",
        panel="1B365D",
    ),
    "soe": Theme(
        key="soe",
        bg="FFFFFF",
        primary="8C1D18",
        accent="8C1D18",
        gold="B48A3E",
        card="FAF8F5",
        tag="F6F3EC",
        ink="1F2329",
        muted="6B6560",
        border="E6DFD5",
        rounded=False,
        top_band=True,
        closing="汇报完毕 · 敬请各位领导批评指正",
        deep="8C1D18",
        header="8C1D18",
        tag_border="D4BC8B",
        faint="8C857B",
        panel="8C1D18",
    ),
}

THEME_ALIASES = {
    "1": "tech",
    "tech": "tech",
    "大厂": "tech",
    "2": "exec",
    "exec": "exec",
    "咨询": "exec",
    "3": "soe",
    "soe": "soe",
    "国企": "soe",
}


def die(message: str) -> None:
    print(message, file=sys.stderr)
    raise SystemExit(1)


def s(value) -> str:
    if value is None:
        return ""
    return str(value).strip()


def as_dict(value):
    return value if isinstance(value, dict) else {}


def as_list(value):
    return value if isinstance(value, list) else []


def rgb(hex_color: str) -> RGBColor:
    raw = hex_color.lstrip("#")
    return RGBColor(int(raw[0:2], 16), int(raw[2:4], 16), int(raw[4:6], 16))


def mix(hex_color: str, amount: float, base: str = "FFFFFF") -> str:
    def channel(text: str, index: int) -> int:
        return int(text[index : index + 2], 16)

    fg = hex_color.lstrip("#")
    bg = base.lstrip("#")
    parts = []
    for index in (0, 2, 4):
        value = round(channel(fg, index) * amount + channel(bg, index) * (1 - amount))
        parts.append(f"{max(0, min(255, value)):02X}")
    return "".join(parts)


# Linux 网页预览器常退回更宽的开源黑体。折行和降字号都按这个系数预留宽度。
WIDTH_SAFETY = 1.18


def weighted_units(text: str) -> float:
    total = 0.0
    for char in text:
        total += 0.55 if ord(char) <= 0x007E else 1.0
    return total * WIDTH_SAFETY


def text_fits(text: str, avail_w: float, avail_h: float, pt: float, line_spacing: float) -> bool:
    unit_w = pt / 72.0 * 1.02
    chars_per_line = max(1.0, avail_w / unit_w)
    lines = 0
    for para in str(text).split("\n"):
        units = weighted_units(para)
        if units <= 0:
            lines += 1
            continue
        lines += max(1, math.ceil(units / chars_per_line - 1e-6))
    line_h = (pt / 72.0) * max(line_spacing, 1.0) * 1.02
    return lines * line_h <= avail_h + 0.01


def fit_font_size(text, box_w, box_h, max_pt, min_pt, line_spacing, pad_x, pad_y) -> float:
    max_pt = float(max_pt)
    min_pt = min(float(min_pt), max_pt)
    avail_w = box_w - pad_x * 2
    avail_h = box_h - pad_y * 2
    if avail_w <= 0.15 or avail_h <= 0.12:
        return min_pt
    pt = max_pt
    while True:
        if text_fits(text, avail_w, avail_h, pt, line_spacing):
            return pt
        if pt <= min_pt + 0.01:
            return min_pt
        pt = max(min_pt, pt - 0.5)


def disable_shadow(shape) -> None:
    """去掉主题继承的投影，并写空 effectLst，避免 PowerPoint / WPS / Keynote 发灰阴影。"""
    if shape is None:
        return
    try:
        shape.shadow.inherit = False
    except Exception:
        pass
    element = getattr(shape, "_element", None)
    if element is None:
        return
    sp_pr = element.find(qn("p:spPr"))
    if sp_pr is not None:
        for child in list(sp_pr):
            if child.tag == qn("a:effectLst"):
                sp_pr.remove(child)
        sp_pr.append(parse_xml(f'<a:effectLst xmlns:a="{A_NS}"/>'))
    style = element.find(qn("p:style"))
    if style is not None:
        effect = style.find(qn("a:effectRef"))
        if effect is None:
            style.append(parse_xml(f'<a:effectRef xmlns:a="{A_NS}" idx="0"/>'))
        else:
            effect.set("idx", "0")


def stamp_tree(element) -> None:
    for node in element.iter():
        if node.tag not in RPR_TAGS:
            continue
        for name in ("latin", "ea", "cs"):
            child = node.find(qn(f"a:{name}"))
            if child is None:
                child = parse_xml(f'<a:{name} xmlns:a="{A_NS}" typeface="{FONT}"/>')
                node.append(child)
            else:
                child.set("typeface", FONT)


def style_run(run, size_pt: float, bold: bool, color: str) -> None:
    run.font.name = FONT
    run.font.size = Pt(size_pt)
    run.font.bold = bool(bold)
    run.font.italic = False
    run.font.color.rgb = rgb(color)
    r_pr = run._r.get_or_add_rPr()
    r_pr.set("lang", "zh-CN")
    r_pr.set("altLang", "en-US")
    stamp_tree(r_pr)


def add_rect(slide, x, y, w, h, fill, line=None, line_pt=0.75, rounded=False, adj=0.08):
    if w <= 0 or h <= 0:
        return None
    kind = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shape = slide.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
    shape.fill.solid()
    shape.fill.fore_color.rgb = rgb(fill)
    if line is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = rgb(line)
        shape.line.width = Pt(line_pt)
    if rounded:
        try:
            shape.adjustments[0] = adj
        except Exception:
            pass
    disable_shadow(shape)
    return shape


def add_text(
    slide,
    x,
    y,
    w,
    h,
    text,
    *,
    size=14,
    min_size=None,
    bold=False,
    color="1D2129",
    align="left",
    valign="middle",
    spacing=1.08,
    pad_x=0.04,
    pad_y=0.03,
    highlight=False,
):
    text = s(text)
    if not text or w <= 0 or h <= 0:
        return None
    if min_size is None:
        min_size = min(size, max(8, size - 4))
    fitted = fit_font_size(text, w, h, size, min_size, spacing, pad_x, pad_y)
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    frame = box.text_frame
    frame.word_wrap = True
    frame.auto_size = MSO_AUTO_SIZE.NONE
    frame.margin_left = Inches(pad_x)
    frame.margin_right = Inches(pad_x)
    frame.margin_top = Inches(pad_y)
    frame.margin_bottom = Inches(pad_y)
    frame._txBody.bodyPr.set("anchor", ANCHOR[valign])

    def write_line(paragraph, line):
        paragraph.alignment = ALIGN[align]
        paragraph.line_spacing = spacing
        paragraph.space_before = Pt(0)
        paragraph.space_after = Pt(0)
        if highlight:
            paragraph.clear()
            for piece, emph in highlight_pieces(line):
                run = paragraph.add_run()
                run.text = piece
                style_run(run, fitted, True if emph else bold, color)
        else:
            paragraph.text = line
            for run in paragraph.runs:
                style_run(run, fitted, bold, color)

    lines = text.split("\n")
    write_line(frame.paragraphs[0], lines[0])
    for line in lines[1:]:
        write_line(frame.add_paragraph(), line)
    disable_shadow(box)
    return box


def add_card(slide, theme: Theme, x, y, w, h):
    # tech 圆角卡也保留细边框；其余圆角主题仍无边框
    line = theme.border if (theme.key == "tech" or not theme.rounded) else None
    add_rect(slide, x, y, w, h, theme.card, line=line, line_pt=0.75, rounded=theme.rounded, adj=0.04)


def draw_chip(slide, theme: Theme, x, y, text, *, pt=10.5, width=None) -> float:
    text = s(text)
    if not text:
        return 0.0
    chip_w = width if width is not None else weighted_units(text) * pt / 72.0 + 0.22
    chip_h = 0.26
    add_rect(
        slide,
        x,
        y,
        chip_w,
        chip_h,
        theme.tag,
        line=theme.tag_border,
        line_pt=0.75,
        rounded=theme.rounded,
        adj=0.16,
    )
    add_text(
        slide,
        x,
        y,
        chip_w,
        chip_h,
        text,
        size=pt,
        min_size=pt,
        bold=True,
        color=theme.deep,
        align="center",
        valign="middle",
        spacing=1.0,
        pad_x=0.04,
        pad_y=0.02,
    )
    return chip_w


def set_bg(slide, color: str) -> None:
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = rgb(color)


def add_chrome(slide, theme: Theme) -> None:
    set_bg(slide, theme.bg)
    if theme.top_band:
        add_rect(slide, 0, 0, SLIDE_W, 0.048, theme.primary)
        add_rect(slide, 0, 0.048, SLIDE_W, 0.025, theme.gold)
    else:
        add_rect(slide, 0, 0, SLIDE_W, 0.04, theme.primary)


def finish(slide) -> None:
    for shape in slide.shapes:
        stamp_tree(shape._element)
        if getattr(shape, "has_chart", False):
            stamp_tree(shape.chart.element)


def blank_layout(prs):
    for layout in prs.slide_layouts:
        if (layout.name or "").strip().lower() == "blank":
            return layout
    return prs.slide_layouts[min(6, len(prs.slide_layouts) - 1)]


def new_slide(prs, theme: Theme):
    slide = prs.slides.add_slide(blank_layout(prs))
    add_chrome(slide, theme)
    return slide


def add_header(slide, theme: Theme, kicker: str, right_text: str = "") -> None:
    add_text(
        slide,
        CONTENT_LEFT,
        0.46,
        7.8,
        0.32,
        kicker,
        size=13,
        min_size=12,
        bold=True,
        color=theme.primary,
        valign="middle",
        spacing=1.0,
    )
    if right_text:
        add_text(
            slide,
            8.2,
            0.46,
            4.533,
            0.32,
            right_text,
            size=12,
            min_size=10,
            color=theme.muted,
            align="right",
            valign="middle",
            spacing=1.0,
        )
    add_rect(slide, CONTENT_LEFT, 0.84, CONTENT_WIDTH, 0.01, theme.border)


def sources_line(sources, width_in: float, pt: float = 8.5) -> str:
    """页脚只留一行。超过 4 个文件，或拼起来放不下时，收成前若干个文件名加总数。"""
    names = []
    seen = set()
    for item in sources or []:
        name = s(item)
        if name and name not in seen:
            seen.add(name)
            names.append(name)
    if not names:
        return ""
    prefix = "数据来源："
    limit = max(1.0, width_in - 0.12)

    def text_width(text: str) -> float:
        return weighted_units(text) * (pt / 72.0) * 1.02

    full = prefix + "、".join(names)
    if len(names) <= 4 and text_width(full) <= limit:
        return full
    shown = names[:4]
    while True:
        body = "、".join(shown)
        suffix = f" 等共 {len(names)} 份文档" if body else f"共 {len(names)} 份文档"
        text = prefix + body + suffix
        if not shown or text_width(text) <= limit:
            return text
        shown.pop()


def add_sources(slide, theme: Theme, sources) -> None:
    line = sources_line(sources, CONTENT_WIDTH)
    if not line:
        return
    add_text(
        slide,
        CONTENT_LEFT,
        6.72,
        CONTENT_WIDTH,
        0.26,
        line,
        size=8.5,
        min_size=8.5,
        color=theme.muted,
        valign="middle",
        spacing=1.0,
    )


def identity_line(meta) -> str:
    parts = [s(meta.get("department")), s(meta.get("period"))]
    return "  ·  ".join(part for part in parts if part)


_HIGHLIGHT_RE = re.compile(
    r"[¥￥]\s*\d[\d,]*(?:\.\d+)?(?:\s*万)?"
    r"|[+-]?\d+(?:\.\d+)?\s*(?:%|pt)"
    r"|\d+(?:\.\d+)?\s*(?:小时|秒钟|分钟|人时|秒)"
    r"|\d+(?:\.\d+)?\s*(?:个|家|件|次|天)"
)
_TITLE_SUFFIXES = ("年度工作总结", "年度工作复盘", "工作总结", "工作复盘")


def _unit_width(char: str) -> float:
    base = 0.55 if ord(char) <= 0x007E else 1.0
    return base * WIDTH_SAFETY


def wrap_lines(text: str, width_in: float, pt: float, pad_x: float = 0.04):
    avail = max(0.4, width_in - pad_x * 2)
    limit = max(1.0, avail / (pt / 72.0 * 1.02))
    lines = []
    for para in str(text).split("\n"):
        current = []
        units = 0.0
        if para == "":
            lines.append("")
            continue
        for char in para:
            unit = _unit_width(char)
            if current and units + unit > limit + 1e-6:
                lines.append("".join(current))
                current = [char]
                units = unit
            else:
                current.append(char)
                units += unit
        if current:
            lines.append("".join(current))
    return lines


def _orphan_line(line: str) -> bool:
    core = re.sub(r"[\s·,，。、]", "", line or "")
    if not core:
        return False
    han = sum(1 for char in core if ord(char) > 0x007E)
    ascii_count = sum(1 for char in core if ord(char) <= 0x007E)
    return han <= 2 and ascii_count <= 1


def semantic_title_split(title: str) -> str:
    year = re.search(r"(?:19|20)\d{2}", title)
    if year and year.start() >= 2:
        left = title[: year.start()].strip(" ·")
        right = title[year.start() :].strip()
        if left and right and weighted_units(left) >= 2 and weighted_units(right) >= 4:
            return left + "\n" + right
    for suffix in _TITLE_SUFFIXES:
        index = title.find(suffix)
        if index >= 2:
            left = title[:index].strip(" ·")
            right = title[index:].strip()
            if left and right:
                return left + "\n" + right
    return title


def cover_title_height(text: str, box_w: float, pt: float, spacing: float = 1.05, pad_y: float = 0.03) -> float:
    lines = max(1, len(wrap_lines(text, box_w, pt)))
    line_h = (pt / 72.0) * max(spacing, 1.0) * 1.02
    return lines * line_h + pad_y * 2 + 0.04


def force_year_line_break(title: str) -> str:
    """超过 12 字且含四位年份、又没有手写换行时，在年份前断开，避免把「工作总结」劈开。"""
    if "\n" in title or len(title) <= 12:
        return title
    year = re.search(r"(?:19|20)\d{2}", title)
    if year is None or year.start() < 1:
        return title
    left = title[: year.start()].strip(" ·")
    right = title[year.start() :].strip()
    if not left or not right:
        return title
    return left + "\n" + right


def prepare_cover_title(title: str, box_w: float):
    """一行能放下用 38pt。会换行的长标题收到 36/34/32pt，并避开 1–2 字孤行。"""
    text = force_year_line_break(title)
    hinted = "\n" not in text and (
        bool(re.search(r"(?:19|20)\d{2}", text)) or any(suffix in text for suffix in _TITLE_SUFFIXES)
    )
    lines_at_max = wrap_lines(text, box_w, 38)
    orphan_at_max = len(lines_at_max) >= 2 and _orphan_line(lines_at_max[-1])
    if hinted and orphan_at_max:
        split = semantic_title_split(text)
        if "\n" in split:
            text = split

    def acceptable(pt: float, max_lines: int) -> bool:
        lines = wrap_lines(text, box_w, pt)
        if not lines or _orphan_line(lines[-1]):
            return False
        return len(lines) <= max_lines

    if acceptable(38, 1):
        return text, 38.0
    for pt in (36, 34, 32):
        if acceptable(pt, 3):
            return text, float(pt)
    return text, 32.0


def highlight_pieces(text: str):
    pieces = []
    cursor = 0
    for match in _HIGHLIGHT_RE.finditer(text):
        start, end = match.start(), match.end()
        after = text[end : end + 1]
        before = text[max(0, start - 1) : start]
        token = text[start:end]
        neighbor_before = text[start - 1] if start else ""
        neighbor_after = text[end] if end < len(text) else ""
        if after in ("月", "日", "点") or before in ("Q", "P", "第", "V", "v"):
            continue
        if neighbor_before in "-/" or neighbor_after in "-/":
            continue
        if ":" in token:
            continue
        if start > cursor:
            pieces.append((text[cursor:start], False))
        pieces.append((match.group(0), True))
        cursor = end
    if cursor < len(text):
        pieces.append((text[cursor:], False))
    return pieces or [(text, False)]


def find_year(*texts) -> str:
    for text in texts:
        match = re.search(r"(?:19|20)\d{2}", text or "")
        if match:
            return match.group(0)
    return ""


def metric_baseline(item) -> str:
    for key in ("baseline", "prev"):
        value = s(item.get(key))
        if value:
            return value
    return ""


def normalize_metrics(items, limit: int):
    rows = []
    for item in as_list(items):
        if not isinstance(item, dict):
            continue
        label = s(item.get("label"))
        value = s(item.get("value"))
        baseline = metric_baseline(item)
        delta = s(item.get("delta"))
        if not any((label, value, baseline, delta)):
            continue
        rows.append({"label": label, "value": value, "baseline": baseline, "delta": delta})
        if len(rows) >= limit:
            break
    return rows


def chart_pairs(overview):
    values = as_list(overview.get("chartValues"))
    categories = as_list(overview.get("chartCategories"))
    pairs = []
    for index, raw in enumerate(values):
        number = to_float(raw)
        if number is None:
            continue
        label = s(categories[index]) if index < len(categories) and s(categories[index]) else str(len(pairs) + 1)
        pairs.append((label, number))
    return pairs


def to_float(value):
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    if isinstance(value, str):
        try:
            return float(value.replace(",", "").replace("%", "").strip())
        except ValueError:
            return None
    return None


def clean_records(items, keys):
    rows = []
    for item in as_list(items):
        if not isinstance(item, dict):
            continue
        if any(s(item.get(key)) for key in keys):
            rows.append(item)
    return rows


def keywords_of(meta):
    words = []
    for item in as_list(meta.get("keywords")):
        word = s(item)
        if word:
            words.append(word)
        if len(words) >= 3:
            break
    return words


def sources_of(meta):
    names = []
    seen = set()
    for item in as_list(meta.get("sources")):
        name = s(item)
        if name and name not in seen:
            seen.add(name)
            names.append(name)
    return names


def has_core(data) -> bool:
    meta = as_dict(data.get("meta"))
    overview = as_dict(data.get("dataOverview"))
    if s(meta.get("title")) or s(meta.get("annualThesis")) or s(overview.get("actionTitle")):
        return True
    if normalize_metrics(overview.get("heroMetrics"), 3):
        return True
    if normalize_metrics(overview.get("subMetrics"), 7):
        return True
    if clean_records(data.get("campaigns"), ("title", "resultAnchor", "challenge", "action", "result")):
        return True
    if clean_records(data.get("reviews"), ("title", "issue", "rootCause", "fix")):
        return True
    if clean_records(data.get("plans"), ("goal", "target", "action", "timeline")):
        return True
    if chart_pairs(overview):
        return True
    return False


def add_aside_mark(slide, x, y, w, h, text: str, color: str) -> None:
    """右侧面板底部英文角标，略拉字距。"""
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    frame = box.text_frame
    frame.word_wrap = False
    frame.auto_size = MSO_AUTO_SIZE.NONE
    frame.margin_left = Inches(0)
    frame.margin_right = Inches(0)
    frame.margin_top = Inches(0)
    frame.margin_bottom = Inches(0)
    frame._txBody.bodyPr.set("anchor", "ctr")
    paragraph = frame.paragraphs[0]
    paragraph.alignment = PP_ALIGN.LEFT
    paragraph.space_before = Pt(0)
    paragraph.space_after = Pt(0)
    run = paragraph.add_run()
    run.text = text
    style_run(run, 8.5, False, color)
    r_pr = run._r.get_or_add_rPr()
    r_pr.set("spc", "220")  # 字距：百分之一磅
    disable_shadow(box)


ASIDE_LEFT = 9.15
ASIDE_TOP = 1.42
ASIDE_WIDTH = 3.60
ASIDE_HEIGHT = 5.05
KEYWORD_PANEL_GAP = 0.35


def draw_aside(slide, theme: Theme, year: str) -> None:
    x, y, w, h = ASIDE_LEFT, ASIDE_TOP, ASIDE_WIDTH, ASIDE_HEIGHT
    toc = (("01", "年度数据全景"), ("02", "核心战役复盘"), ("03", "问题复盘与明年计划"))
    left = x + 0.28
    inner = w - 0.56

    if theme.key == "tech":
        # 浅冷灰圆角面板：无左缘竖条，避免直角切破圆角
        add_rect(
            slide,
            x,
            y,
            w,
            h,
            theme.panel,
            line=theme.border,
            line_pt=0.75,
            rounded=True,
            adj=0.035,
        )
        year_color = theme.ink
        num_color = theme.primary
        title_color = "1F2937"
        rule = "CBD5E1"
        mark_color = "94A3B8"
    else:
        add_rect(slide, x, y, w, h, theme.primary, rounded=theme.rounded, adj=0.035)
        if theme.key == "soe":
            year_color = "E6D2AE"
            num_color = "E6D2AE"
            title_color = "FFFFFF"
            rule = theme.gold
            mark_color = "C9AE82"
            add_rect(slide, x, y, w, 0.02, theme.gold)
            add_rect(slide, x, y + h - 0.02, w, 0.02, theme.gold)
        else:
            # exec：纯白留给年份与目录标题，序号/分割线用钢蓝拉开层次
            year_color = "FFFFFF"
            num_color = "8CB3D9"
            title_color = "FFFFFF"
            rule = "4A6B94"
            mark_color = "6E8EB2"

    if year:
        add_text(
            slide,
            left,
            y + 0.38,
            inner,
            1.2,
            year,
            size=60,
            min_size=44,
            bold=True,
            color=year_color,
            align="left",
            valign="middle",
            spacing=1.0,
        )
    add_rect(slide, left, y + 1.72, inner, 0.015, rule)
    # 目录行距略松，减轻面板下半空旷感
    cursor = y + 2.08
    row_step = 0.74
    for num, title in toc:
        add_text(
            slide,
            left,
            cursor,
            0.48,
            0.42,
            num,
            size=13,
            min_size=11,
            bold=True,
            color=num_color,
            align="left",
            valign="middle",
            spacing=1.0,
        )
        add_text(
            slide,
            left + 0.50,
            cursor,
            inner - 0.50,
            0.42,
            title,
            size=13,
            min_size=11,
            bold=False,
            color=title_color,
            align="left",
            valign="middle",
            spacing=1.0,
        )
        cursor += row_step

    # 底边内侧角标，与目录左对齐
    add_aside_mark(slide, left, y + h - 0.32 - 0.22, inner, 0.28, "ANNUAL REVIEW", mark_color)


def draw_keywords(slide, theme: Theme, x, y, max_w, words) -> None:
    if not words:
        return
    pt = 12.0
    pad = 0.28
    gap = 0.16
    min_pt = 9.0
    min_pad = 0.12

    def row_widths(size, extra):
        return [weighted_units(word) * size / 72.0 + extra for word in words]

    def total(size, extra):
        widths = row_widths(size, extra)
        if len(widths) <= 1:
            return sum(widths)
        return sum(widths) + gap * (len(widths) - 1)

    while total(pt, pad) > max_w and pt > min_pt:
        pt -= 0.5
    while total(pt, pad) > max_w and pad > min_pad + 0.001:
        pad = max(min_pad, pad - 0.02)
    row_widths = row_widths(pt, pad)
    need = sum(row_widths) + gap * (len(row_widths) - 1)
    if need > max_w and need > 0:
        scale = max_w / need
        row_widths = [width * scale for width in row_widths]
    cursor = x
    height = 0.36
    text_pad = max(0.03, pad / 2)
    for word, width in zip(words, row_widths):
        if cursor >= x + max_w - 0.01:
            break
        width = min(width, x + max_w - cursor)
        add_rect(
            slide,
            cursor,
            y,
            width,
            height,
            theme.tag,
            line=theme.tag_border,
            line_pt=0.75,
            rounded=theme.rounded,
            adj=0.28,
        )
        add_text(
            slide,
            cursor,
            y,
            width,
            height,
            word,
            size=pt,
            min_size=pt,
            bold=True,
            color=theme.deep,
            align="center",
            valign="middle",
            spacing=1.0,
            pad_x=text_pad,
            pad_y=0.02,
        )
        cursor += width + gap


def add_cover(prs, theme: Theme, meta) -> None:
    slide = prs.slides.add_slide(blank_layout(prs))
    set_bg(slide, theme.bg)
    if theme.top_band:
        add_rect(slide, 0, 0, SLIDE_W, 0.048, theme.primary)
        add_rect(slide, 0, 0.048, SLIDE_W, 0.025, theme.gold)
    else:
        bar_w = 0.06 if theme.key == "tech" else 0.11
        add_rect(slide, 0, 0, bar_w, SLIDE_H, theme.primary)
    title = s(meta.get("title")) or "年度工作总结"
    thesis = s(meta.get("annualThesis"))
    year = find_year(s(meta.get("period")), title, thesis)
    words = keywords_of(meta)
    title_top = 1.58
    title_gap = 0.35
    box_w = 7.5
    title_text, title_pt = prepare_cover_title(title, box_w)
    natural_h = cover_title_height(title_text, box_w, title_pt)
    tail = title_gap
    if thesis:
        tail += 1.12
    if words:
        tail += (0.16 if thesis else 0.0) + 0.40
    max_h = max(0.55, 6.42 - title_top - tail)
    capped = natural_h > max_h + 0.01
    title_h = min(natural_h, max_h)
    add_text(
        slide,
        0.72,
        title_top,
        box_w,
        title_h,
        title_text,
        size=title_pt,
        min_size=22 if capped else title_pt,
        bold=True,
        color=theme.ink,
        valign="top",
        spacing=1.05,
    )
    cursor = title_top + title_h + title_gap
    if thesis:
        add_text(
            slide,
            0.72,
            cursor,
            box_w,
            1.12,
            thesis,
            size=15,
            min_size=12,
            color=theme.ink,
            valign="top",
            spacing=1.4,
        )
        cursor += 1.12 + 0.16
    if words:
        keyword_max_w = max(1.2, ASIDE_LEFT - KEYWORD_PANEL_GAP - 0.72)
        draw_keywords(slide, theme, 0.72, cursor, keyword_max_w, words)
    line = identity_line(meta)
    if line:
        add_text(
            slide,
            0.72,
            6.58,
            7.4,
            0.34,
            line,
            size=13,
            min_size=11,
            color=theme.muted,
            valign="middle",
            spacing=1.0,
        )
    draw_aside(slide, theme, year)
    finish(slide)


def draw_kpis(slide, theme: Theme, y, height, metrics) -> None:
    count = len(metrics)
    gap = 0.16 if count > 1 else 0
    width = (CONTENT_WIDTH - gap * (count - 1)) / count
    for index, metric in enumerate(metrics):
        x = CONTENT_LEFT + index * (width + gap)
        add_card(slide, theme, x, y, width, height)
        if theme.rounded:
            add_rect(slide, x + 0.14, y + 0.1, width - 0.28, 0.035, theme.primary, rounded=True, adj=0.5)
        else:
            add_rect(slide, x, y, width, 0.04, theme.primary)
            if theme.top_band:
                add_rect(slide, x, y + 0.04, width, 0.012, theme.gold)
        left = x + 0.16
        inner = width - 0.32
        add_text(
            slide,
            left,
            y + 0.18,
            inner,
            0.26,
            metric["label"],
            size=12,
            min_size=10,
            color=theme.muted,
            valign="middle",
            spacing=1.0,
        )
        add_text(
            slide,
            left,
            y + 0.44,
            inner,
            0.64,
            metric["value"],
            size=34,
            min_size=20,
            bold=True,
            color=theme.ink,
            valign="middle",
            spacing=1.0,
            pad_x=0.02,
            pad_y=0.02,
        )
        meta_y = y + height - 0.46
        used = 0.0
        delta = metric["delta"]
        if delta:
            pill_w = min(weighted_units(delta) * 11 / 72.0 + 0.26, inner * 0.62)
            pill_line = theme.tag_border if theme.key == "soe" else None
            add_rect(
                slide,
                left,
                meta_y,
                pill_w,
                0.30,
                theme.tag,
                line=pill_line,
                line_pt=0.75,
                rounded=theme.rounded,
                adj=0.5,
            )
            add_text(
                slide,
                left,
                meta_y,
                pill_w,
                0.30,
                delta,
                size=11,
                min_size=9,
                bold=True,
                color=theme.deep if theme.key == "soe" else theme.accent,
                align="center",
                valign="middle",
                spacing=1.0,
            )
            used = pill_w + 0.1
        if metric["baseline"]:
            add_text(
                slide,
                left + used,
                meta_y,
                max(0.4, inner - used),
                0.30,
                f"基准 {metric['baseline']}",
                size=11,
                min_size=9,
                color=theme.muted,
                valign="middle",
                spacing=1.0,
            )


def tx_pr_xml(size_pt: float, color: str, bold: bool) -> str:
    weight = "1" if bold else "0"
    size = str(int(round(size_pt * 100)))
    return (
        f'<c:txPr xmlns:c="{C_NS}" xmlns:a="{A_NS}">'
        f"<a:bodyPr/><a:lstStyle/><a:p><a:pPr>"
        f'<a:defRPr sz="{size}" b="{weight}" lang="zh-CN" altLang="en-US">'
        f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>'
        f'<a:latin typeface="{FONT}"/><a:ea typeface="{FONT}"/><a:cs typeface="{FONT}"/>'
        f"</a:defRPr></a:pPr><a:endParaRPr lang=\"zh-CN\"/></a:p></c:txPr>"
    )


def replace_tx_pr(parent, size_pt: float, color: str, bold: bool = False) -> None:
    fresh = parse_xml(tx_pr_xml(size_pt, color, bold))
    old = parent.find(qn("c:txPr"))
    if old is not None:
        parent.replace(old, fresh)
        return
    cross = parent.find(qn("c:crossAx"))
    if cross is not None:
        cross.addprevious(fresh)
    else:
        parent.append(fresh)


def nice_step(span: float) -> float:
    span = abs(span) or 1.0
    exp = math.floor(math.log10(span))
    base = span / (10 ** exp)
    if base <= 1.5:
        frac = 0.2
    elif base <= 3:
        frac = 0.5
    elif base <= 7:
        frac = 1.0
    else:
        frac = 2.0
    return frac * (10 ** exp)


def axis_limits(points, column: bool):
    lo = min(points)
    hi = max(points)
    span = hi - lo
    if span <= 1e-9:
        span = abs(hi) * 0.2 or 1.0
    if column and lo >= 0:
        raw_min = 0.0
        raw_max = hi + span * 0.25
    else:
        raw_min = lo - span * 0.3
        raw_max = hi + span * 0.25
        if lo >= 0 and raw_min < 0:
            raw_min = 0.0
    if raw_max <= raw_min:
        raw_max = raw_min + span
    step = nice_step(raw_max - raw_min)
    nice_min = math.floor(raw_min / step + 1e-9) * step
    nice_max = math.ceil(raw_max / step - 1e-9) * step
    if nice_min > lo:
        nice_min -= step
    if nice_max < hi:
        nice_max += step
    if lo >= 0 and nice_min < 0:
        nice_min = 0.0
    if nice_max <= nice_min:
        nice_max = nice_min + step
    return round(nice_min, 6), round(nice_max, 6)


def chart_number_format(title, series_name, points) -> str:
    """纵轴和数据标签只看图表标题与序列名。百分号不能从主指标串过来。"""
    blob = f"{s(title)} {s(series_name)}"
    fractional = not all(abs(point - round(point)) < 1e-6 for point in points)
    if "%" in blob or "％" in blob or "率" in blob:
        return '0.0"%"' if fractional else '0"%"'
    return "0.0" if fractional else "0"


def no_line_sppr():
    return parse_xml(
        f'<c:spPr xmlns:c="{C_NS}" xmlns:a="{A_NS}"><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>'
    )


def first_child(element, tag):
    for child in element.iter(tag):
        return child
    return None


def strip_chart_borders(chart) -> None:
    space = chart.element
    old = space.find(qn("c:spPr"))
    fresh = no_line_sppr()
    if old is not None:
        space.replace(old, fresh)
    else:
        chart_node = space.find(qn("c:chart"))
        if chart_node is not None:
            chart_node.addnext(fresh)
        else:
            space.append(fresh)
    plot = first_child(space, qn("c:plotArea"))
    if plot is None:
        return
    old_plot = plot.find(qn("c:spPr"))
    if old_plot is not None:
        plot.replace(old_plot, no_line_sppr())
    else:
        plot.append(no_line_sppr())


def set_plot_layout(chart) -> None:
    plot = first_child(chart.element, qn("c:plotArea"))
    if plot is None:
        return
    for child in list(plot):
        if child.tag == qn("c:layout"):
            plot.remove(child)
    layout = parse_xml(
        f'<c:layout xmlns:c="{C_NS}"><c:manualLayout>'
        f'<c:layoutTarget val="inner"/>'
        f'<c:xMode val="edge"/><c:yMode val="edge"/>'
        f'<c:x val="0.07"/><c:y val="0.16"/>'
        f'<c:w val="0.90"/><c:h val="0.74"/>'
        f"</c:manualLayout></c:layout>"
    )
    plot.insert(0, layout)


def apply_chart_fonts(chart, ink: str, muted: str, category_pt: float = 10) -> None:
    for axis in chart.element.iter(qn("c:catAx")):
        replace_tx_pr(axis, category_pt, muted, False)
    for axis in chart.element.iter(qn("c:valAx")):
        replace_tx_pr(axis, 10, muted, False)
    for labels in chart.element.iter(qn("c:dLbls")):
        replace_tx_pr(labels, 9, muted, False)
    title = chart.element.find(qn("c:title"))
    if title is not None:
        overlay = title.find(qn("c:overlay"))
        if overlay is None:
            title.append(parse_xml(f'<c:overlay xmlns:c="{C_NS}" val="0"/>'))
        else:
            overlay.set("val", "0")
    stamp_tree(chart.element)


def _set_num_fmt(parent, code: str) -> None:
    existing = parent.find(qn("c:numFmt"))
    if existing is not None:
        parent.remove(existing)
    escaped = code.replace("&", "&amp;").replace('"', "&quot;")
    node = parse_xml(f'<c:numFmt xmlns:c="{C_NS}" formatCode="{escaped}" sourceLinked="0"/>')
    sp_pr = parent.find(qn("c:spPr"))
    if sp_pr is not None:
        sp_pr.addprevious(node)
        return
    anchor = parent.find(qn("c:showLegendKey"))
    if anchor is not None:
        anchor.addprevious(node)
        return
    parent.append(node)


def _endpoint_labels(series, count: int, fmt: str) -> None:
    """折线点太多时只保留首尾标签，其余点交给纵轴。"""
    labels = series._element.get_or_add_dLbls()
    show = labels.get_or_add_showVal()
    show.val = False
    _set_num_fmt(labels, fmt)
    last = max(0, count - 1)
    for idx in (0, last):
        point = labels.get_or_add_dLbl_for_point(idx)
        show = point.find(qn("c:showVal"))
        if show is None:
            point.append(parse_xml(f'<c:showVal xmlns:c="{C_NS}" val="1"/>'))
        else:
            show.set("val", "1")
        _set_num_fmt(point, fmt)


def draw_chart(slide, theme: Theme, x, y, w, h, overview, pairs) -> None:
    labels = [label for label, _ in pairs]
    values = [value for _, value in pairs]
    column = len(values) == 2
    chart_type = XL_CHART_TYPE.COLUMN_CLUSTERED if column else XL_CHART_TYPE.LINE_MARKERS
    data = CategoryChartData()
    data.categories = labels
    data.add_series(s(overview.get("chartSeriesName")) or "数值", values)
    graphic = slide.shapes.add_chart(chart_type, Inches(x), Inches(y), Inches(w), Inches(h), data)
    chart = graphic.chart
    chart.has_legend = False
    title = s(overview.get("chartTitle"))
    if title:
        chart.has_title = True
        frame = chart.chart_title.text_frame
        frame.word_wrap = True
        paragraph = frame.paragraphs[0]
        paragraph.text = title
        for run in paragraph.runs:
            style_run(run, 12, True, theme.ink)
    else:
        chart.has_title = False
    series = chart.series[0]
    plot = chart.plots[0]
    if column:
        series.format.fill.solid()
        series.format.fill.fore_color.rgb = rgb(theme.primary)
        series.format.line.fill.background()
        try:
            plot.gap_width = 80
        except Exception:
            pass
    else:
        series.format.line.color.rgb = rgb(theme.primary)
        series.format.line.width = Pt(2.25)
        try:
            series.smooth = False
        except Exception:
            pass
        series.marker.style = XL_MARKER_STYLE.CIRCLE
        series.marker.size = 7
        series.marker.format.fill.solid()
        series.marker.format.fill.fore_color.rgb = rgb(theme.primary)
        series.marker.format.line.color.rgb = rgb(theme.primary)
    fmt = chart_number_format(overview.get("chartTitle"), overview.get("chartSeriesName"), values)
    dense = (not column) and len(values) > 6
    category_pt = 8.5 if dense else 10
    if dense:
        _endpoint_labels(series, len(values), fmt)
    else:
        plot.has_data_labels = True
        labels_fmt = plot.data_labels
        labels_fmt.font.size = Pt(9)
        labels_fmt.font.bold = False
        labels_fmt.font.name = FONT
        labels_fmt.font.color.rgb = rgb(theme.muted)
        labels_fmt.number_format = fmt
        try:
            labels_fmt.position = XL_LABEL_POSITION.ABOVE
        except Exception:
            pass
    category = chart.category_axis
    value_axis = chart.value_axis
    for axis in (category, value_axis):
        axis.tick_labels.font.size = Pt(category_pt if axis is category else 10)
        axis.tick_labels.font.name = FONT
        axis.tick_labels.font.color.rgb = rgb(theme.muted)
        axis.major_tick_mark = XL_TICK_MARK.NONE
        axis.minor_tick_mark = XL_TICK_MARK.NONE
    category.has_major_gridlines = False
    category.format.line.color.rgb = rgb(theme.border)
    category.format.line.width = Pt(0.75)
    value_axis.has_major_gridlines = True
    value_axis.has_minor_gridlines = False
    value_axis.major_gridlines.format.line.color.rgb = rgb("E5E6EB")
    value_axis.major_gridlines.format.line.width = Pt(0.75)
    value_axis.format.line.fill.background()
    value_axis.tick_labels.number_format = fmt
    minimum, maximum = axis_limits(values, column)
    value_axis.minimum_scale = minimum
    value_axis.maximum_scale = maximum
    for node in chart.element.iter(qn("c:varyColors")):
        node.set("val", "0")
    set_plot_layout(chart)
    strip_chart_borders(chart)
    apply_chart_fonts(chart, theme.ink, theme.muted, category_pt)
    disable_shadow(graphic)


def set_cell_border(cell, bottom) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    for edge in ("lnL", "lnR", "lnT", "lnB"):
        node = tc_pr.find(qn(f"a:{edge}"))
        if node is not None:
            tc_pr.remove(node)

    def edge_xml(name: str, color: str | None) -> str:
        if color is None:
            return f'<a:{name} xmlns:a="{A_NS}" w="0"><a:noFill/></a:{name}>'
        return (
            f'<a:{name} xmlns:a="{A_NS}" w="6350" cap="flat" cmpd="sng" algn="ctr">'
            f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill><a:prstDash val="solid"/></a:{name}>'
        )

    for name in ("lnL", "lnR", "lnT"):
        tc_pr.append(parse_xml(edge_xml(name, None)))
    tc_pr.append(parse_xml(edge_xml("lnB", bottom)))


def neutralize_table(table) -> None:
    tbl_pr = table._tbl.tblPr
    for child in list(tbl_pr):
        if child.tag == qn("a:tableStyleId"):
            tbl_pr.remove(child)
    tbl_pr.append(
        parse_xml(
            f'<a:tableStyleId xmlns:a="{A_NS}">{{5940675A-B579-460E-94D1-54222C63F5DA}}</a:tableStyleId>'
        )
    )
    for attr in ("firstRow", "bandRow", "lastRow", "firstCol", "lastCol", "bandCol"):
        tbl_pr.set(attr, "0")


def fit_cell_size(text: str, col_w: float, steps: tuple[float, ...], pad_x: float = 0.06) -> float:
    """按列宽从大到小选一档字号。最小一档仍放不下时保留它，并靠换行兜底。"""
    avail = max(0.2, col_w - pad_x * 2)
    for pt in steps:
        if weighted_units(text) * (pt / 72.0) * 1.02 <= avail + 0.01:
            return float(pt)
    return float(steps[-1])


def write_cell(cell, text, size, min_size, bold, color, align, col_w, row_h, size_steps=None) -> None:
    text = "" if text is None else str(text)
    if size_steps:
        fitted = fit_cell_size(text, col_w, size_steps)
    else:
        fitted = fit_font_size(text, col_w, row_h, size, min_size, 1.05, 0.06, 0.05)
    frame = cell.text_frame
    frame.word_wrap = True
    frame.auto_size = MSO_AUTO_SIZE.NONE
    paragraph = frame.paragraphs[0]
    paragraph.alignment = ALIGN[align]
    paragraph.line_spacing = 1.0
    paragraph.space_before = Pt(0)
    paragraph.space_after = Pt(0)
    paragraph.text = text
    for run in paragraph.runs:
        style_run(run, fitted, bold, color)


def paint_cell(cell, fill: str, bottom) -> None:
    cell.fill.solid()
    cell.fill.fore_color.rgb = rgb(fill)
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    cell.margin_left = Inches(0.06)
    cell.margin_right = Inches(0.06)
    cell.margin_top = Inches(0.05)
    cell.margin_bottom = Inches(0.05)
    set_cell_border(cell, bottom)


def stacked_heights(n_body, area_h, header, body, stretch_from):
    if n_body <= 0:
        return header, body, header
    if n_body >= stretch_from:
        body = max(0.32, (area_h - header) / n_body)
        return header, body, area_h
    need = header + body * n_body
    if need > area_h:
        body = max(0.32, (area_h - header) / n_body)
        return header, body, header + body * n_body
    return header, body, need


def add_table(
    slide,
    x,
    y,
    w,
    headers,
    rows,
    ratios,
    theme: Theme,
    emphasize,
    aligns,
    header_h,
    body_h,
    font_size=12,
    body_steps=None,
):
    total_h = header_h + body_h * len(rows)
    shape = slide.shapes.add_table(1 + len(rows), len(headers), Inches(x), Inches(y), Inches(w), Inches(total_h))
    table = shape.table
    neutralize_table(table)
    widths = [w * ratio for ratio in ratios]
    widths[-1] = w - sum(widths[:-1])
    for index, width in enumerate(widths):
        table.columns[index].width = Inches(width)
    table.rows[0].height = Inches(header_h)
    for index in range(len(rows)):
        table.rows[index + 1].height = Inches(body_h)
    shape.height = Inches(total_h)
    for col, text in enumerate(headers):
        cell = table.cell(0, col)
        paint_cell(cell, theme.header, None)
        write_cell(cell, text, 11, 10, True, "FFFFFF", aligns[col], widths[col], header_h)
    for row_index, row in enumerate(rows):
        fill = "FFFFFF" if row_index % 2 == 0 else theme.card
        for col, text in enumerate(row):
            cell = table.cell(row_index + 1, col)
            paint_cell(cell, fill, theme.border)
            emphasized = col in emphasize
            write_cell(
                cell,
                text,
                font_size,
                9,
                False,
                theme.accent if emphasized else theme.ink,
                aligns[col],
                widths[col],
                body_h,
                size_steps=body_steps,
            )
    disable_shadow(shape)
    return shape


SUB_METRIC_LIMIT = 7
PLAN_ROW_LIMIT = 5


def draw_sub_table(slide, theme: Theme, x, y, w, area_h, metrics) -> None:
    metrics = list(metrics)[:SUB_METRIC_LIMIT]
    rows = [(item["label"], item["value"], item["baseline"], item["delta"]) for item in metrics]
    if not rows:
        return
    header_h, body_h, _ = stacked_heights(len(rows), area_h, 0.40, 0.44, 5)
    add_table(
        slide,
        x,
        y,
        w,
        ["指标", "当前", "基准", "变化"],
        rows,
        [0.35, 0.24, 0.25, 0.16],
        theme,
        {3},
        ["left", "right", "right", "right"],
        header_h,
        body_h,
        10.5,
        body_steps=(10.5, 9, 8.5),
    )


def add_overview(prs, theme: Theme, meta, overview, heroes, subs, pairs, sources) -> None:
    slide = new_slide(prs, theme)
    add_header(slide, theme, "年度数据全景", s(meta.get("department")))
    y = 0.98
    title = s(overview.get("actionTitle"))
    if title:
        add_rect(slide, CONTENT_LEFT, y + 0.08, 0.06, 0.30, theme.primary)
        add_text(
            slide,
            CONTENT_LEFT + 0.16,
            y,
            CONTENT_WIDTH - 0.16,
            0.46,
            title,
            size=16,
            min_size=13,
            bold=True,
            color=theme.ink,
            valign="middle",
            spacing=1.05,
        )
        y = 1.56
    if heroes:
        draw_kpis(slide, theme, y, 1.64, heroes)
        y += 1.80
    area_bottom = 6.62 if sources else 6.96
    if pairs or subs:
        area_h = max(1.2, area_bottom - y)
        show_chart = len(pairs) >= 2
        if show_chart and subs:
            chart_w = CONTENT_WIDTH * 0.46
            gap = 0.18
            table_w = CONTENT_WIDTH - chart_w - gap
            draw_chart(slide, theme, CONTENT_LEFT, y, chart_w, area_h, overview, pairs)
            draw_sub_table(slide, theme, CONTENT_LEFT + chart_w + gap, y, table_w, area_h, subs)
        elif show_chart:
            draw_chart(slide, theme, CONTENT_LEFT, y, CONTENT_WIDTH, area_h, overview, pairs)
        elif subs:
            draw_sub_table(slide, theme, CONTENT_LEFT, y, CONTENT_WIDTH, area_h, subs)
    add_sources(slide, theme, sources)
    finish(slide)


def paginate(items):
    count = len(items)
    if count <= 3:
        sizes = [count] if count else []
    elif count == 4:
        sizes = [2, 2]
    elif count == 5:
        sizes = [3, 2]
    else:
        sizes = []
        index = 0
        while index < count:
            sizes.append(min(3, count - index))
            index += 3
    pages = []
    cursor = 0
    for size in sizes:
        pages.append(items[cursor : cursor + size])
        cursor += size
    return pages


def draw_campaign_card(slide, theme: Theme, x, y, w, h, index: int, item) -> None:
    add_card(slide, theme, x, y, w, h)
    if theme.rounded:
        # 卡片内部缩进横条，避免顶缘直角色条切破圆角
        bar_h = 0.04 if theme.key == "tech" else 0.045
        add_rect(slide, x + 0.16, y + 0.12, w - 0.32, bar_h, theme.primary)
        cursor = y + 0.26
    else:
        add_rect(slide, x, y, w, 0.05, theme.primary)
        if theme.top_band:
            add_rect(slide, x, y + 0.05, w, 0.012, theme.gold)
            cursor = y + 0.14
        else:
            cursor = y + 0.12
    pad = 0.16
    left = x + pad
    inner = w - pad * 2
    add_text(
        slide,
        left,
        cursor,
        0.46,
        0.36,
        f"{index:02d}",
        size=13,
        min_size=11,
        bold=True,
        color=theme.primary,
        valign="middle",
        spacing=1.0,
    )
    add_text(
        slide,
        left + 0.46,
        cursor,
        inner - 0.46,
        0.40,
        s(item.get("title")),
        size=14,
        min_size=11,
        bold=True,
        color=theme.ink,
        valign="middle",
        spacing=1.0,
    )
    cursor += 0.44
    add_text(
        slide,
        left,
        cursor,
        inner,
        0.50,
        s(item.get("resultAnchor")),
        size=26,
        min_size=16,
        bold=True,
        color=theme.primary,
        valign="middle",
        spacing=1.0,
    )
    cursor += 0.54
    add_text(
        slide,
        left,
        cursor,
        inner,
        0.28,
        s(item.get("resultLabel")),
        size=12,
        min_size=10,
        color=theme.muted,
        valign="middle",
        spacing=1.0,
    )
    cursor += 0.34
    add_rect(slide, left, cursor, inner, 0.012, theme.primary if theme.top_band else theme.border)
    if theme.top_band:
        add_rect(slide, left, cursor + 0.016, inner, 0.01, theme.gold)
        cursor += 0.20
    else:
        cursor += 0.16
    blocks = [
        ("卡点", s(item.get("challenge"))),
        ("动作", s(item.get("action"))),
        ("结果", s(item.get("result"))),
    ]
    blocks = [(name, body) for name, body in blocks if body]
    if not blocks:
        return
    usable = (y + h - 0.18) - cursor
    gaps = max(0, len(blocks) - 1)
    body_h = 0.72
    block_gap = 0.16
    fixed = len(blocks) * (0.30 + body_h) + gaps * block_gap
    extra = usable - fixed
    if extra > 0:
        body_h += extra * 0.45 / len(blocks)
        if gaps:
            block_gap += extra * 0.55 / gaps
    else:
        body_h = max(0.5, (usable - 0.30 * len(blocks) - 0.1 * gaps) / len(blocks))
        block_gap = 0.1
    for name, body in blocks:
        draw_chip(slide, theme, left, cursor, name)
        add_text(
            slide,
            left,
            cursor + 0.30,
            inner,
            body_h,
            body,
            size=13,
            min_size=10,
            color=theme.ink,
            valign="top",
            spacing=1.2,
            highlight=True,
        )
        cursor += 0.30 + body_h + block_gap


def add_campaign_slide(prs, theme: Theme, meta, page, page_no, page_count, start_index, sources) -> None:
    slide = new_slide(prs, theme)
    kicker = "核心战役复盘" if page_count == 1 else f"核心战役复盘  ·  {page_no} / {page_count}"
    add_header(slide, theme, kicker, s(meta.get("department")))
    count = len(page)
    gap = 0.16
    top = 1.02
    bottom = 6.58 if sources else 6.72
    card_h = bottom - top
    if count == 1:
        card_w = (CONTENT_WIDTH - gap) / 2
    else:
        card_w = (CONTENT_WIDTH - gap * (count - 1)) / count
    for index, item in enumerate(page):
        x = CONTENT_LEFT + index * (card_w + gap)
        draw_campaign_card(slide, theme, x, top, card_w, card_h, start_index + index + 1, item)
    add_sources(slide, theme, sources)
    finish(slide)


def add_section_label(slide, theme: Theme, x, y, w, text) -> None:
    add_rect(slide, x, y + 0.06, 0.055, 0.20, theme.primary)
    add_text(
        slide,
        x + 0.12,
        y,
        w - 0.12,
        0.32,
        text,
        size=14,
        min_size=12,
        bold=True,
        color=theme.ink,
        valign="middle",
        spacing=1.0,
    )


def draw_review_card(slide, theme: Theme, x, y, w, h, item) -> None:
    add_card(slide, theme, x, y, w, h)
    left = x + 0.14
    inner = w - 0.28
    add_text(
        slide,
        left,
        y + 0.12,
        inner,
        0.40,
        s(item.get("title")),
        size=13,
        min_size=11,
        bold=True,
        color=theme.ink,
        valign="middle",
        spacing=1.0,
    )
    rows = [
        ("问题与损失", s(item.get("issue"))),
        ("根因定位", s(item.get("rootCause"))),
        ("已补机制", s(item.get("fix"))),
    ]
    rows = [(name, body) for name, body in rows if body]
    if not rows:
        return
    cursor = y + 0.58
    remain = max(0.6, y + h - 0.12 - cursor)
    slot = remain / len(rows)
    body_size = 12.5 if h >= 2.2 else 11.5
    label_w = 1.08
    for name, body in rows:
        draw_chip(slide, theme, left, cursor, name, width=label_w)
        add_text(
            slide,
            left + label_w + 0.1,
            cursor,
            inner - label_w - 0.1,
            max(0.36, slot - 0.06),
            body,
            size=body_size,
            min_size=10,
            color=theme.ink,
            valign="top",
            spacing=1.15,
            highlight=True,
        )
        cursor += slot


def add_review_slide(prs, theme: Theme, meta, reviews, plans, sources) -> None:
    slide = new_slide(prs, theme)
    add_header(slide, theme, "问题复盘与明年计划", s(meta.get("department")))
    top = 1.00
    content_top = 1.40
    content_bottom = 6.62 if sources else 6.96
    gap = 0.18
    if reviews and plans:
        left_w = CONTENT_WIDTH * 0.42
        right_w = CONTENT_WIDTH - left_w - gap
        left_x = CONTENT_LEFT
        right_x = left_x + left_w + gap
    elif reviews:
        left_w = CONTENT_WIDTH
        left_x = CONTENT_LEFT
        right_w = 0
        right_x = CONTENT_LEFT
    else:
        left_w = 0
        left_x = CONTENT_LEFT
        right_w = CONTENT_WIDTH
        right_x = CONTENT_LEFT
    if reviews:
        add_section_label(slide, theme, left_x, top, left_w, "问题复盘")
        card_gap = 0.12
        card_h = (content_bottom - content_top - card_gap * (len(reviews) - 1)) / len(reviews)
        for index, item in enumerate(reviews):
            y = content_top + index * (card_h + card_gap)
            draw_review_card(slide, theme, left_x, y, left_w, card_h, item)
    if plans:
        plans = list(plans)[:PLAN_ROW_LIMIT]
        add_section_label(slide, theme, right_x, top, right_w, "明年行动计划")
        rows = [
            (s(item.get("goal")), s(item.get("target")), s(item.get("action")), s(item.get("timeline")))
            for item in plans
        ]
        area_h = content_bottom - content_top
        header_h = 0.42
        body_h = max(0.36, (area_h - header_h) / max(1, len(rows)))
        add_table(
            slide,
            right_x,
            content_top,
            right_w,
            ["目标项", "量化红线", "核心动作", "节点"],
            rows,
            [0.20, 0.25, 0.38, 0.17],
            theme,
            {1},
            ["left", "left", "left", "center"],
            header_h,
            body_h,
            11,
        )
    add_sources(slide, theme, sources)
    finish(slide)


def add_closing(prs, theme: Theme, meta) -> None:
    slide = new_slide(prs, theme)
    line_w = 0.64
    line_x = (SLIDE_W - line_w) / 2
    add_rect(slide, line_x, 3.02, line_w, 0.02, theme.primary)
    if theme.top_band:
        add_rect(slide, line_x, 3.05, line_w, 0.016, theme.gold)
    add_text(
        slide,
        0.8,
        3.22,
        SLIDE_W - 1.6,
        0.72,
        theme.closing,
        size=32,
        min_size=20,
        bold=True,
        color=theme.ink,
        align="center",
        valign="middle",
        spacing=1.05,
    )
    line = identity_line(meta)
    if line:
        add_text(
            slide,
            0.8,
            4.05,
            SLIDE_W - 1.6,
            0.36,
            line,
            size=13,
            min_size=11,
            color=theme.faint,
            align="center",
            valign="middle",
            spacing=1.0,
        )
    finish(slide)


def resolve_theme(raw: str) -> Theme:
    text = (raw or "").strip().strip("'\"")
    key = text.lower()
    name = THEME_ALIASES.get(key) or THEME_ALIASES.get(text)
    if name is None:
        if "大厂" in text or "科技蓝" in text:
            name = "tech"
        elif "咨询" in text or "高管" in text or "麦肯锡" in text:
            name = "exec"
        elif "国企" in text or "政务" in text:
            name = "soe"
    if name is None:
        die("无法识别主题：请使用 1 / 2 / 3、tech / exec / soe，或 大厂 / 咨询 / 国企")
    return THEMES[name]


def load_json(path: str):
    file = Path(path)
    if not file.is_file():
        die(f"找不到输入文件：{file}")
    try:
        return json.loads(file.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        die(f"JSON 无法解析：{exc}")


def build(data, theme: Theme):
    meta = as_dict(data.get("meta"))
    overview = as_dict(data.get("dataOverview"))
    heroes = normalize_metrics(overview.get("heroMetrics"), 3)
    subs = normalize_metrics(overview.get("subMetrics"), SUB_METRIC_LIMIT)[:SUB_METRIC_LIMIT]
    pairs = chart_pairs(overview)
    campaigns = clean_records(data.get("campaigns"), ("title", "resultAnchor", "challenge", "action", "result"))
    reviews = clean_records(data.get("reviews"), ("title", "issue", "rootCause", "fix"))
    plans = clean_records(data.get("plans"), ("goal", "target", "action", "timeline"))[:PLAN_ROW_LIMIT]
    sources = sources_of(meta)
    pages = paginate(campaigns)
    has_overview = bool(s(overview.get("actionTitle")) or heroes or subs or pairs)
    has_p4 = bool(reviews or plans)

    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)
    title = s(meta.get("title")) or "年度工作总结"
    prs.core_properties.title = title
    prs.core_properties.subject = s(meta.get("period"))
    prs.core_properties.author = s(meta.get("department"))
    prs.core_properties.last_modified_by = s(meta.get("department"))

    add_cover(prs, theme, meta)
    if has_overview:
        overview_sources = sources if not pages and not has_p4 else []
        add_overview(prs, theme, meta, overview, heroes, subs, pairs, overview_sources)
    for index, page in enumerate(pages):
        last = index == len(pages) - 1
        page_sources = sources if last and not has_p4 else []
        start = sum(len(item) for item in pages[:index])
        add_campaign_slide(prs, theme, meta, page, index + 1, len(pages), start, page_sources)
    if has_p4:
        add_review_slide(prs, theme, meta, reviews, plans, sources)
    add_closing(prs, theme, meta)
    return prs


def main(argv=None) -> None:
    parser = argparse.ArgumentParser(description="生成 16:9 原生可编辑年度总结 PPTX")
    parser.add_argument("input_json")
    parser.add_argument("output_pptx")
    parser.add_argument("--theme", required=True)
    args = parser.parse_args(argv)
    theme = resolve_theme(args.theme)
    data = load_json(args.input_json)
    if not isinstance(data, dict):
        die("JSON 根节点必须是对象")
    if not has_core(data):
        die("没有可生成的内容：标题、指标、战役、复盘和计划均为空")
    out = Path(args.output_pptx)
    if out.exists() and out.is_dir():
        die(f"输出路径是目录：{out}")
    out.parent.mkdir(parents=True, exist_ok=True)
    build(data, theme).save(str(out))
    print(out)


if __name__ == "__main__":
    main()
