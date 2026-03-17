"""
Core PowerPoint creation engine.
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt, Emu


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _hex_to_rgb(hex_color: str) -> RGBColor:
    """Convert a hex colour string like '#1f4e79' to RGBColor."""
    hex_color = hex_color.lstrip("#")
    r, g, b = int(hex_color[0:2], 16), int(hex_color[2:4], 16), int(hex_color[4:6], 16)
    return RGBColor(r, g, b)


def _apply_paragraph_format(para, bold: bool = False, italic: bool = False,
                             font_size: int | None = None,
                             font_color: str | None = None,
                             alignment: str | None = None) -> None:
    align_map = {
        "left": PP_ALIGN.LEFT,
        "center": PP_ALIGN.CENTER,
        "right": PP_ALIGN.RIGHT,
        "justify": PP_ALIGN.JUSTIFY,
    }
    if alignment and alignment.lower() in align_map:
        para.alignment = align_map[alignment.lower()]

    for run in para.runs:
        run.font.bold = bold
        run.font.italic = italic
        if font_size:
            run.font.size = Pt(font_size)
        if font_color:
            run.font.color.rgb = _hex_to_rgb(font_color)


# ---------------------------------------------------------------------------
# Theme
# ---------------------------------------------------------------------------

@dataclass
class Theme:
    background: str = "#FFFFFF"
    title_color: str = "#1F4E79"
    body_color: str = "#333333"
    accent: str = "#2E75B6"
    title_font_size: int = 36
    body_font_size: int = 20
    font_name: str = "Calibri"

    @classmethod
    def from_dict(cls, data: dict) -> "Theme":
        return cls(**{k: v for k, v in data.items() if k in cls.__dataclass_fields__})

    @classmethod
    def preset(cls, name: str) -> "Theme":
        presets = {
            "default": cls(),
            "dark": cls(
                background="#1E1E1E",
                title_color="#FFFFFF",
                body_color="#CCCCCC",
                accent="#61AFEF",
            ),
            "corporate": cls(
                background="#F5F5F5",
                title_color="#003366",
                body_color="#222222",
                accent="#CC0000",
            ),
            "minimal": cls(
                background="#FFFFFF",
                title_color="#111111",
                body_color="#555555",
                accent="#888888",
            ),
            "vibrant": cls(
                background="#FFFFFF",
                title_color="#E63946",
                body_color="#1D3557",
                accent="#457B9D",
            ),
        }
        return presets.get(name.lower(), cls())


# ---------------------------------------------------------------------------
# Slide data models
# ---------------------------------------------------------------------------

@dataclass
class SlideSpec:
    """Base class for slide specifications."""
    layout: str = "blank"
    notes: str = ""
    background: str | None = None  # override theme background per-slide


@dataclass
class TitleSlideSpec(SlideSpec):
    layout: str = "title"
    title: str = ""
    subtitle: str = ""


@dataclass
class ContentSlideSpec(SlideSpec):
    layout: str = "content"
    title: str = ""
    bullets: list[str] = field(default_factory=list)
    body: str = ""  # raw text alternative to bullets


@dataclass
class TwoColumnSlideSpec(SlideSpec):
    layout: str = "two_column"
    title: str = ""
    left_title: str = ""
    left_bullets: list[str] = field(default_factory=list)
    right_title: str = ""
    right_bullets: list[str] = field(default_factory=list)


@dataclass
class ImageSlideSpec(SlideSpec):
    layout: str = "image"
    title: str = ""
    image_path: str = ""
    caption: str = ""


@dataclass
class BlankSlideSpec(SlideSpec):
    layout: str = "blank"
    title: str = ""
    body: str = ""


# ---------------------------------------------------------------------------
# Slide builder helpers
# ---------------------------------------------------------------------------

_SLIDE_W = Inches(13.33)
_SLIDE_H = Inches(7.5)

_MARGIN = Inches(0.5)
_TITLE_H = Inches(1.1)
_CONTENT_TOP = Inches(1.7)
_CONTENT_H = Inches(5.3)


def _fill_background(slide, hex_color: str) -> None:
    from pptx.oxml.ns import qn
    from lxml import etree

    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = _hex_to_rgb(hex_color)


def _add_textbox(slide, left, top, width, height, text: str,
                 font_name: str = "Calibri", font_size: int = 20,
                 bold: bool = False, color: str = "#333333",
                 alignment: str = "left", word_wrap: bool = True):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = word_wrap
    p = tf.paragraphs[0]
    p.text = text
    run = p.runs[0] if p.runs else p.add_run()
    run.text = text
    run.font.name = font_name
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.color.rgb = _hex_to_rgb(color)
    align_map = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER,
                 "right": PP_ALIGN.RIGHT}
    p.alignment = align_map.get(alignment.lower(), PP_ALIGN.LEFT)
    return txBox


def _add_bullets_textbox(slide, left, top, width, height,
                         bullets: list[str], theme: Theme):
    from pptx.util import Pt
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True

    for i, bullet in enumerate(bullets):
        # Detect indentation level by leading spaces / dashes
        level = 0
        text = bullet
        if bullet.startswith("    "):
            level = 1
            text = bullet.lstrip()
        if text.startswith("- ") or text.startswith("* "):
            text = text[2:]

        if i == 0:
            para = tf.paragraphs[0]
        else:
            para = tf.add_paragraph()

        para.level = level
        run = para.add_run()
        run.text = text
        run.font.name = theme.font_name
        run.font.size = Pt(theme.body_font_size - level * 2)
        run.font.color.rgb = _hex_to_rgb(theme.body_color)
    return txBox


def _add_divider(slide, top, color: str = "#2E75B6"):
    from pptx.util import Pt
    line = slide.shapes.add_shape(
        1,  # MSO_SHAPE_TYPE.LINE — use connector instead
        _MARGIN, top, _SLIDE_W - 2 * _MARGIN, Inches(0.02)
    )
    line.fill.solid()
    line.fill.fore_color.rgb = _hex_to_rgb(color)
    line.line.fill.background()


# ---------------------------------------------------------------------------
# Slide builders
# ---------------------------------------------------------------------------

def build_title_slide(prs: Presentation, spec: TitleSlideSpec, theme: Theme) -> None:
    slide_layout = prs.slide_layouts[6]  # blank
    slide = prs.slides.add_slide(slide_layout)

    bg = spec.background or theme.background
    _fill_background(slide, bg)

    # Accent bar on left
    bar = slide.shapes.add_shape(
        1, 0, 0, Inches(0.35), _SLIDE_H
    )
    bar.fill.solid()
    bar.fill.fore_color.rgb = _hex_to_rgb(theme.accent)
    bar.line.fill.background()

    # Title
    _add_textbox(
        slide,
        Inches(0.6), Inches(2.5), Inches(11.5), Inches(1.5),
        spec.title,
        font_name=theme.font_name,
        font_size=theme.title_font_size + 8,
        bold=True,
        color=theme.title_color,
        alignment="left",
    )

    # Subtitle
    if spec.subtitle:
        _add_textbox(
            slide,
            Inches(0.6), Inches(4.2), Inches(11.5), Inches(1.2),
            spec.subtitle,
            font_name=theme.font_name,
            font_size=theme.body_font_size + 2,
            bold=False,
            color=theme.body_color,
            alignment="left",
        )

    if spec.notes:
        slide.notes_slide.notes_text_frame.text = spec.notes


def build_content_slide(prs: Presentation, spec: ContentSlideSpec, theme: Theme) -> None:
    slide_layout = prs.slide_layouts[6]  # blank
    slide = prs.slides.add_slide(slide_layout)

    bg = spec.background or theme.background
    _fill_background(slide, bg)

    # Header bar
    header = slide.shapes.add_shape(
        1, 0, 0, _SLIDE_W, Inches(1.3)
    )
    header.fill.solid()
    header.fill.fore_color.rgb = _hex_to_rgb(theme.accent)
    header.line.fill.background()

    # Title
    _add_textbox(
        slide,
        _MARGIN, Inches(0.1), _SLIDE_W - 2 * _MARGIN, Inches(1.1),
        spec.title,
        font_name=theme.font_name,
        font_size=theme.title_font_size,
        bold=True,
        color="#FFFFFF",
        alignment="left",
    )

    # Bullets or body text
    if spec.bullets:
        _add_bullets_textbox(
            slide,
            _MARGIN, _CONTENT_TOP, _SLIDE_W - 2 * _MARGIN, _CONTENT_H,
            spec.bullets, theme
        )
    elif spec.body:
        _add_textbox(
            slide,
            _MARGIN, _CONTENT_TOP, _SLIDE_W - 2 * _MARGIN, _CONTENT_H,
            spec.body,
            font_name=theme.font_name,
            font_size=theme.body_font_size,
            color=theme.body_color,
        )

    if spec.notes:
        slide.notes_slide.notes_text_frame.text = spec.notes


def build_two_column_slide(prs: Presentation, spec: TwoColumnSlideSpec, theme: Theme) -> None:
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)

    bg = spec.background or theme.background
    _fill_background(slide, bg)

    # Header bar
    header = slide.shapes.add_shape(
        1, 0, 0, _SLIDE_W, Inches(1.3)
    )
    header.fill.solid()
    header.fill.fore_color.rgb = _hex_to_rgb(theme.accent)
    header.line.fill.background()

    # Title
    _add_textbox(
        slide,
        _MARGIN, Inches(0.1), _SLIDE_W - 2 * _MARGIN, Inches(1.1),
        spec.title,
        font_name=theme.font_name,
        font_size=theme.title_font_size,
        bold=True,
        color="#FFFFFF",
        alignment="left",
    )

    col_w = Inches(6.0)
    col_gap = Inches(0.33)
    left_left = _MARGIN
    right_left = _MARGIN + col_w + col_gap

    # Left column header
    if spec.left_title:
        _add_textbox(
            slide, left_left, _CONTENT_TOP, col_w, Inches(0.5),
            spec.left_title,
            font_name=theme.font_name, font_size=theme.body_font_size,
            bold=True, color=theme.title_color,
        )
    # Left column content
    if spec.left_bullets:
        _add_bullets_textbox(
            slide, left_left, _CONTENT_TOP + Inches(0.6),
            col_w, _CONTENT_H - Inches(0.6),
            spec.left_bullets, theme,
        )

    # Vertical divider
    div = slide.shapes.add_shape(
        1, _MARGIN + col_w + Inches(0.1), _CONTENT_TOP, Inches(0.03), _CONTENT_H
    )
    div.fill.solid()
    div.fill.fore_color.rgb = _hex_to_rgb(theme.accent)
    div.line.fill.background()

    # Right column header
    if spec.right_title:
        _add_textbox(
            slide, right_left, _CONTENT_TOP, col_w, Inches(0.5),
            spec.right_title,
            font_name=theme.font_name, font_size=theme.body_font_size,
            bold=True, color=theme.title_color,
        )
    # Right column content
    if spec.right_bullets:
        _add_bullets_textbox(
            slide, right_left, _CONTENT_TOP + Inches(0.6),
            col_w, _CONTENT_H - Inches(0.6),
            spec.right_bullets, theme,
        )

    if spec.notes:
        slide.notes_slide.notes_text_frame.text = spec.notes


def build_image_slide(prs: Presentation, spec: ImageSlideSpec, theme: Theme) -> None:
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)

    bg = spec.background or theme.background
    _fill_background(slide, bg)

    # Header bar
    header = slide.shapes.add_shape(
        1, 0, 0, _SLIDE_W, Inches(1.3)
    )
    header.fill.solid()
    header.fill.fore_color.rgb = _hex_to_rgb(theme.accent)
    header.line.fill.background()

    # Title
    _add_textbox(
        slide,
        _MARGIN, Inches(0.1), _SLIDE_W - 2 * _MARGIN, Inches(1.1),
        spec.title,
        font_name=theme.font_name,
        font_size=theme.title_font_size,
        bold=True,
        color="#FFFFFF",
        alignment="left",
    )

    img_path = Path(spec.image_path)
    if img_path.exists():
        caption_h = Inches(0.4) if spec.caption else Inches(0)
        img_h = _CONTENT_H - caption_h - Inches(0.2)
        slide.shapes.add_picture(
            str(img_path),
            _MARGIN, _CONTENT_TOP, _SLIDE_W - 2 * _MARGIN, img_h
        )
        if spec.caption:
            _add_textbox(
                slide,
                _MARGIN, _CONTENT_TOP + img_h + Inches(0.1),
                _SLIDE_W - 2 * _MARGIN, caption_h,
                spec.caption,
                font_name=theme.font_name,
                font_size=theme.body_font_size - 4,
                color=theme.body_color,
                alignment="center",
            )
    else:
        # Placeholder rectangle
        placeholder = slide.shapes.add_shape(
            1, _MARGIN, _CONTENT_TOP, _SLIDE_W - 2 * _MARGIN, _CONTENT_H - Inches(0.5)
        )
        placeholder.fill.solid()
        placeholder.fill.fore_color.rgb = _hex_to_rgb("#DDDDDD")
        placeholder.line.color.rgb = _hex_to_rgb("#AAAAAA")
        _add_textbox(
            slide,
            _MARGIN, _CONTENT_TOP + Inches(2), _SLIDE_W - 2 * _MARGIN, Inches(1),
            f"[Image not found: {spec.image_path}]",
            font_name=theme.font_name, font_size=theme.body_font_size - 2,
            color="#888888", alignment="center",
        )

    if spec.notes:
        slide.notes_slide.notes_text_frame.text = spec.notes


def build_blank_slide(prs: Presentation, spec: BlankSlideSpec, theme: Theme) -> None:
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)

    bg = spec.background or theme.background
    _fill_background(slide, bg)

    if spec.title:
        _add_textbox(
            slide,
            _MARGIN, _MARGIN, _SLIDE_W - 2 * _MARGIN, Inches(1.0),
            spec.title,
            font_name=theme.font_name,
            font_size=theme.title_font_size,
            bold=True,
            color=theme.title_color,
        )

    if spec.body:
        top = (Inches(1.6) if spec.title else Inches(1.0))
        _add_textbox(
            slide,
            _MARGIN, top, _SLIDE_W - 2 * _MARGIN, _SLIDE_H - top - _MARGIN,
            spec.body,
            font_name=theme.font_name,
            font_size=theme.body_font_size,
            color=theme.body_color,
        )

    if spec.notes:
        slide.notes_slide.notes_text_frame.text = spec.notes


# ---------------------------------------------------------------------------
# Spec loader
# ---------------------------------------------------------------------------

def _parse_slide(data: dict) -> SlideSpec:
    layout = data.get("layout", "content").lower()
    builders = {
        "title": TitleSlideSpec,
        "content": ContentSlideSpec,
        "two_column": TwoColumnSlideSpec,
        "image": ImageSlideSpec,
        "blank": BlankSlideSpec,
    }
    cls = builders.get(layout, ContentSlideSpec)
    init_fields = cls.__dataclass_fields__.keys()
    kwargs = {k: v for k, v in data.items() if k in init_fields}
    return cls(**kwargs)


# ---------------------------------------------------------------------------
# Main builder
# ---------------------------------------------------------------------------

def create_presentation(
    slides: list[dict],
    output_path: str | Path,
    theme: Theme | None = None,
    title: str = "Presentation",
    author: str = "",
) -> Path:
    """
    Build a .pptx file from a list of slide dictionaries.

    Each slide dict must have a ``layout`` key. Remaining keys depend on
    the layout type.

    Returns the resolved output Path.
    """
    if theme is None:
        theme = Theme()

    prs = Presentation()
    prs.slide_width = _SLIDE_W
    prs.slide_height = _SLIDE_H

    # Core properties
    props = prs.core_properties
    props.title = title
    if author:
        props.author = author

    layout_builders = {
        "title": build_title_slide,
        "content": build_content_slide,
        "two_column": build_two_column_slide,
        "image": build_image_slide,
        "blank": build_blank_slide,
    }

    for slide_data in slides:
        spec = _parse_slide(slide_data)
        builder = layout_builders.get(spec.layout, build_content_slide)
        builder(prs, spec, theme)

    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))
    return out
