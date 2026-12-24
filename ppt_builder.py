"""PowerPoint (.pptx) builder with modern visual themes and varied slide layouts.

Converts a validated `PresentationContent` object into a widescreen (16:9)
downloadable PowerPoint file stored in an in-memory BytesIO buffer.
"""

from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime
import io

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from models import PresentationContent, SlideContent

# Widescreen 16:9 dimensions
SLIDE_WIDTH = Inches(13.333)
SLIDE_HEIGHT = Inches(7.5)

MARGIN_LEFT = Inches(0.7)
CONTENT_WIDTH = Inches(11.933)


# ---------------------------------------------------------------------------
# Visual Themes (one curated palette per presentation style)
# ---------------------------------------------------------------------------

@dataclass(frozen=True)
class ThemePalette:
    """Color and typography settings for a presentation style."""

    name: str
    bg: str
    hero_bg: str
    hero_shape: str
    card_bg: str
    card_border: str
    primary: str
    accent: str
    accent_soft: str
    text_dark: str
    text_muted: str
    hero_text: str
    hero_muted: str
    title_font: str = "Calibri"
    body_font: str = "Calibri"
    is_dark: bool = False


THEMES: dict[str, ThemePalette] = {
    "Modern Corporate": ThemePalette(
        name="Modern Corporate",
        bg="#F8FAFC",
        hero_bg="#0F2747",
        hero_shape="#1B3B66",
        card_bg="#FFFFFF",
        card_border="#E2E8F0",
        primary="#0F2747",
        accent="#2563EB",
        accent_soft="#DBEAFE",
        text_dark="#1E293B",
        text_muted="#64748B",
        hero_text="#FFFFFF",
        hero_muted="#CBD5E1",
    ),
    "Minimalist Clean": ThemePalette(
        name="Minimalist Clean",
        bg="#FAFAFA",
        hero_bg="#18181B",
        hero_shape="#27272A",
        card_bg="#FFFFFF",
        card_border="#E4E4E7",
        primary="#18181B",
        accent="#4F46E5",
        accent_soft="#EEF2FF",
        text_dark="#27272A",
        text_muted="#71717A",
        hero_text="#FFFFFF",
        hero_muted="#D4D4D8",
    ),
    "Creative Bold": ThemePalette(
        name="Creative Bold",
        bg="#FFFBEB",
        hero_bg="#2E1065",
        hero_shape="#4C1D95",
        card_bg="#FFFFFF",
        card_border="#FDE68A",
        primary="#2E1065",
        accent="#E11D48",
        accent_soft="#FFE4E6",
        text_dark="#1F2937",
        text_muted="#6B7280",
        hero_text="#FFFFFF",
        hero_muted="#E9D5FF",
    ),
    "Academic Research": ThemePalette(
        name="Academic Research",
        bg="#FAF9F6",
        hero_bg="#14532D",
        hero_shape="#166534",
        card_bg="#FFFFFF",
        card_border="#D6D3D1",
        primary="#14532D",
        accent="#B45309",
        accent_soft="#FEF3C7",
        text_dark="#1C1917",
        text_muted="#57534E",
        hero_text="#FFFFFF",
        hero_muted="#DCFCE7",
        title_font="Georgia",
        body_font="Calibri",
    ),
    "Tech Dark": ThemePalette(
        name="Tech Dark",
        bg="#0B1120",
        hero_bg="#060A14",
        hero_shape="#111C35",
        card_bg="#152036",
        card_border="#243452",
        primary="#38BDF8",
        accent="#22D3EE",
        accent_soft="#0C4A6E",
        text_dark="#F1F5F9",
        text_muted="#94A3B8",
        hero_text="#F8FAFC",
        hero_muted="#94A3B8",
        is_dark=True,
    ),
    "Startup Pitch": ThemePalette(
        name="Startup Pitch",
        bg="#FFFFFF",
        hero_bg="#111827",
        hero_shape="#1F2937",
        card_bg="#F9FAFB",
        card_border="#E5E7EB",
        primary="#111827",
        accent="#10B981",
        accent_soft="#D1FAE5",
        text_dark="#111827",
        text_muted="#6B7280",
        hero_text="#FFFFFF",
        hero_muted="#D1D5DB",
    ),
}


def get_theme(style_name: str) -> ThemePalette:
    """Return the theme palette for a presentation style name."""
    return THEMES.get(style_name, THEMES["Modern Corporate"])


def _rgb(hex_color: str) -> RGBColor:
    """Convert a '#RRGGBB' hex string into a python-pptx RGBColor."""
    value = hex_color.lstrip("#")
    return RGBColor(int(value[0:2], 16), int(value[2:4], 16), int(value[4:6], 16))


# ---------------------------------------------------------------------------
# Low-level shape & text helpers
# ---------------------------------------------------------------------------

def _set_background(slide, hex_color: str) -> None:
    """Fill a slide background with a solid color."""
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = _rgb(hex_color)


def _add_rect(
    slide,
    left,
    top,
    width,
    height,
    fill_color: str,
    border_color: str | None = None,
    border_pt: float = 0.75,
    rounded: bool = False,
):
    """Add a styled rectangle or rounded card to a slide."""
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shape = slide.shapes.add_shape(shape_type, left, top, width, height)
    if rounded:
        try:
            shape.adjustments[0] = 0.04
        except (IndexError, ValueError):
            pass

    shape.fill.solid()
    shape.fill.fore_color.rgb = _rgb(fill_color)

    if border_color:
        shape.line.color.rgb = _rgb(border_color)
        shape.line.width = Pt(border_pt)
    else:
        shape.line.fill.background()

    return shape


def _add_textbox(
    slide,
    left,
    top,
    width,
    height,
    text: str = "",
    font_name: str = "Calibri",
    font_size: int = 16,
    color: str = "#1E293B",
    bold: bool = False,
    italic: bool = False,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    valign: MSO_ANCHOR = MSO_ANCHOR.TOP,
    line_spacing: float = 1.2,
):
    """Add a clean, wrapped text box with consistent styling."""
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(0.05)
    tf.margin_right = Inches(0.05)
    tf.margin_top = Inches(0.03)
    tf.margin_bottom = Inches(0.03)

    if text:
        p = tf.paragraphs[0]
        p.alignment = align
        p.line_spacing = line_spacing
        run = p.add_run()
        run.text = text
        run.font.name = font_name
        run.font.size = Pt(font_size)
        run.font.bold = bold
        run.font.italic = italic
        run.font.color.rgb = _rgb(color)

    return box


def _fit_title_size(text: str, base: int = 28, min_size: int = 20) -> int:
    """Slightly shrink long headlines so they stay within 1–2 lines."""
    length = len(text)
    if length > 72:
        return min_size
    if length > 55:
        return max(min_size, base - 4)
    if length > 40:
        return max(min_size, base - 2)
    return base


def _fit_bullet_size(bullets: list[str], base: int = 17, min_size: int = 12) -> int:
    """Dynamically pick a comfortable bullet font size based on density."""
    count = len(bullets)
    total_chars = sum(len(b) for b in bullets)
    if count >= 6 or total_chars > 520:
        return min_size
    if count >= 5 or total_chars > 380:
        return max(min_size, base - 2)
    if count >= 4 or total_chars > 260:
        return max(min_size, base - 1)
    return base


def _populate_bullets(
    slide,
    left,
    top,
    width,
    height,
    bullets: list[str],
    theme: ThemePalette,
    font_size: int | None = None,
    space_after_pt: int = 14,
    numbered: bool = False,
) -> None:
    """Render styled bullet points, bolding lead-in phrases before a colon."""
    if not bullets:
        return

    chosen_size = font_size or _fit_bullet_size(bullets)
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.TOP
    tf.margin_left = Inches(0.05)
    tf.margin_right = Inches(0.05)
    tf.margin_top = Inches(0.04)
    tf.margin_bottom = Inches(0.04)

    for idx, item in enumerate(bullets):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.line_spacing = 1.25
        p.space_after = Pt(space_after_pt)

        marker_text = f"{idx + 1}.  " if numbered else "▸  "
        marker = p.add_run()
        marker.text = marker_text
        marker.font.name = theme.body_font
        marker.font.size = Pt(chosen_size)
        marker.font.bold = True
        marker.font.color.rgb = _rgb(theme.accent)

        # Bold lead-in label when bullet uses "Key Concept: description" format.
        colon_pos = item.find(":")
        if 1 < colon_pos <= 42 and colon_pos < len(item) - 1:
            lead = item[: colon_pos + 1]
            rest = item[colon_pos + 1 :]

            lead_run = p.add_run()
            lead_run.text = lead
            lead_run.font.name = theme.body_font
            lead_run.font.size = Pt(chosen_size)
            lead_run.font.bold = True
            lead_run.font.color.rgb = _rgb(
                theme.text_dark if theme.is_dark else theme.primary
            )

            rest_run = p.add_run()
            rest_run.text = rest
            rest_run.font.name = theme.body_font
            rest_run.font.size = Pt(chosen_size)
            rest_run.font.color.rgb = _rgb(theme.text_dark)
        else:
            body_run = p.add_run()
            body_run.text = item
            body_run.font.name = theme.body_font
            body_run.font.size = Pt(chosen_size)
            body_run.font.color.rgb = _rgb(theme.text_dark)


def _add_speaker_notes(slide, notes_text: str) -> None:
    """Attach presenter speaker notes to a slide when available."""
    if not notes_text or not notes_text.strip():
        return
    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = notes_text.strip()


# ---------------------------------------------------------------------------
# Chrome (header & footer) for content slides
# ---------------------------------------------------------------------------

def _add_slide_chrome(
    slide,
    slide_data: SlideContent,
    deck_title: str,
    total_slides: int,
    theme: ThemePalette,
) -> None:
    """Draw the top accent strip, header, subtitle, and subtle footer."""
    _set_background(slide, theme.bg)

    # Top thin brand accent bar
    _add_rect(slide, Inches(0), Inches(0), SLIDE_WIDTH, Inches(0.09), theme.accent)

    # Subtle slide index pill badge
    pill_w = Inches(0.95)
    pill_h = Inches(0.30)
    pill = _add_rect(
        slide,
        MARGIN_LEFT,
        Inches(0.36),
        pill_w,
        pill_h,
        theme.accent_soft,
        rounded=True,
    )
    pill_tf = pill.text_frame
    pill_tf.margin_left = Inches(0.04)
    pill_tf.margin_right = Inches(0.04)
    pill_tf.margin_top = Inches(0.01)
    pill_tf.margin_bottom = Inches(0.01)
    pill_tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    pill_p = pill_tf.paragraphs[0]
    pill_p.alignment = PP_ALIGN.CENTER
    pill_run = pill_p.add_run()
    pill_run.text = f"SLIDE {slide_data.slide_number}"
    pill_run.font.name = theme.body_font
    pill_run.font.size = Pt(9)
    pill_run.font.bold = True
    pill_run.font.color.rgb = _rgb(theme.accent if theme.is_dark else theme.primary)

    # Slide title
    _add_textbox(
        slide,
        MARGIN_LEFT,
        Inches(0.70),
        CONTENT_WIDTH,
        Inches(0.58),
        text=slide_data.title,
        font_name=theme.title_font,
        font_size=_fit_title_size(slide_data.title, base=28, min_size=21),
        color=theme.text_dark if theme.is_dark else theme.primary,
        bold=True,
        line_spacing=1.08,
    )

    # Subtitle takeaway
    if slide_data.subtitle:
        _add_textbox(
            slide,
            MARGIN_LEFT,
            Inches(1.26),
            CONTENT_WIDTH,
            Inches(0.36),
            text=slide_data.subtitle,
            font_name=theme.body_font,
            font_size=13,
            color=theme.text_muted,
            italic=False,
            line_spacing=1.1,
        )

    # Header divider line
    _add_rect(slide, MARGIN_LEFT, Inches(1.66), CONTENT_WIDTH, Inches(0.02), theme.card_border)
    _add_rect(slide, MARGIN_LEFT, Inches(1.66), Inches(1.4), Inches(0.03), theme.accent)

    # Footer divider + labels
    _add_rect(slide, MARGIN_LEFT, Inches(6.92), CONTENT_WIDTH, Inches(0.015), theme.card_border)

    short_deck_title = deck_title if len(deck_title) <= 68 else deck_title[:65] + "..."
    _add_textbox(
        slide,
        MARGIN_LEFT,
        Inches(6.98),
        Inches(9.0),
        Inches(0.32),
        text=short_deck_title,
        font_name=theme.body_font,
        font_size=10,
        color=theme.text_muted,
        valign=MSO_ANCHOR.MIDDLE,
    )
    _add_textbox(
        slide,
        Inches(10.8),
        Inches(6.98),
        Inches(1.833),
        Inches(0.32),
        text=f"{slide_data.slide_number} / {total_slides}",
        font_name=theme.body_font,
        font_size=10,
        color=theme.text_muted,
        bold=True,
        align=PP_ALIGN.RIGHT,
        valign=MSO_ANCHOR.MIDDLE,
    )


# ---------------------------------------------------------------------------
# Slide layout builders
# ---------------------------------------------------------------------------

def _build_title_slide(
    prs: Presentation,
    content: PresentationContent,
    audience: str,
    style: str,
    theme: ThemePalette,
    include_notes: bool,
) -> None:
    """Create a bold, modern full-bleed hero title slide."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_background(slide, theme.hero_bg)

    # Layered decorative geometric panels on the right for visual depth
    _add_rect(slide, Inches(9.4), Inches(0), Inches(3.933), SLIDE_HEIGHT, theme.hero_shape)
    _add_rect(slide, Inches(9.35), Inches(0), Inches(0.08), SLIDE_HEIGHT, theme.accent)

    # Subtle accent circle motif on right panel
    orb = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(10.35), Inches(2.05), Inches(2.2), Inches(2.2))
    orb.fill.solid()
    orb.fill.fore_color.rgb = _rgb(theme.accent)
    orb.line.fill.background()

    inner_orb = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(10.75), Inches(2.45), Inches(1.4), Inches(1.4))
    inner_orb.fill.solid()
    inner_orb.fill.fore_color.rgb = _rgb(theme.hero_bg)
    inner_orb.line.fill.background()

    # Accent pill tag (style badge)
    tag = _add_rect(slide, Inches(0.95), Inches(1.65), Inches(2.75), Inches(0.38), theme.accent, rounded=True)
    tf = tag.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    run = p.add_run()
    run.text = style.upper()
    run.font.name = theme.body_font
    run.font.size = Pt(10)
    run.font.bold = True
    run.font.color.rgb = _rgb("#FFFFFF")

    # Main presentation title
    title_size = _fit_title_size(content.presentation_title, base=44, min_size=30)
    _add_textbox(
        slide,
        Inches(0.95),
        Inches(2.28),
        Inches(7.9),
        Inches(2.05),
        text=content.presentation_title,
        font_name=theme.title_font,
        font_size=title_size,
        color=theme.hero_text,
        bold=True,
        line_spacing=1.12,
    )

    # Subtitle
    if content.subtitle:
        _add_textbox(
            slide,
            Inches(0.95),
            Inches(4.38),
            Inches(7.7),
            Inches(0.95),
            text=content.subtitle,
            font_name=theme.body_font,
            font_size=19,
            color=theme.hero_muted,
            line_spacing=1.3,
        )

    # Accent rule above metadata
    _add_rect(slide, Inches(0.95), Inches(5.68), Inches(1.8), Inches(0.06), theme.accent)

    # Metadata footer line
    today = datetime.now().strftime("%B %d, %Y")
    meta_text = f"Audience: {audience}   |   {content.total_slides()} Slides   |   {today}"
    _add_textbox(
        slide,
        Inches(0.95),
        Inches(5.92),
        Inches(7.9),
        Inches(0.42),
        text=meta_text,
        font_name=theme.body_font,
        font_size=12,
        color=theme.hero_muted,
    )

    if include_notes:
        _add_speaker_notes(
            slide,
            f"Welcome slide for '{content.presentation_title}'. "
            f"Tailored for {audience} in a {style} style.",
        )


def _build_bullets_slide(
    prs: Presentation,
    slide_data: SlideContent,
    deck_title: str,
    total_slides: int,
    theme: ThemePalette,
    include_notes: bool,
) -> None:
    """Clean single-card bullet layout with left accent stripe."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_slide_chrome(slide, slide_data, deck_title, total_slides, theme)

    # Main content card
    card_top = Inches(1.98)
    card_h = Inches(4.55)
    _add_rect(
        slide,
        MARGIN_LEFT,
        card_top,
        CONTENT_WIDTH,
        card_h,
        theme.card_bg,
        border_color=theme.card_border,
        rounded=True,
    )
    # Left accent bar
    _add_rect(slide, MARGIN_LEFT, card_top + Inches(0.25), Inches(0.11), card_h - Inches(0.50), theme.accent)

    _populate_bullets(
        slide,
        MARGIN_LEFT + Inches(0.48),
        card_top + Inches(0.42),
        CONTENT_WIDTH - Inches(0.88),
        card_h - Inches(0.75),
        slide_data.bullet_points,
        theme,
        font_size=_fit_bullet_size(slide_data.bullet_points, base=18, min_size=13),
        space_after_pt=18,
    )

    if include_notes:
        _add_speaker_notes(slide, slide_data.speaker_notes)


def _build_two_column_slide(
    prs: Presentation,
    slide_data: SlideContent,
    deck_title: str,
    total_slides: int,
    theme: ThemePalette,
    include_notes: bool,
) -> None:
    """Symmetrical two-column comparison card layout."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_slide_chrome(slide, slide_data, deck_title, total_slides, theme)

    gap = Inches(0.43)
    col_w = (CONTENT_WIDTH - gap) / 2
    card_top = Inches(1.98)
    card_h = Inches(4.55)

    columns = [
        (
            MARGIN_LEFT,
            slide_data.left_heading or "Key Perspectives",
            slide_data.bullet_points,
            theme.primary if not theme.is_dark else theme.accent,
        ),
        (
            MARGIN_LEFT + col_w + gap,
            slide_data.right_heading or "Practical Implications",
            slide_data.right_points,
            theme.accent,
        ),
    ]

    for left_pos, heading, points, bar_color in columns:
        _add_rect(
            slide,
            left_pos,
            card_top,
            col_w,
            card_h,
            theme.card_bg,
            border_color=theme.card_border,
            rounded=True,
        )
        # Top colored accent strip
        _add_rect(slide, left_pos + Inches(0.22), card_top, col_w - Inches(0.44), Inches(0.08), bar_color)

        _add_textbox(
            slide,
            left_pos + Inches(0.32),
            card_top + Inches(0.28),
            col_w - Inches(0.64),
            Inches(0.50),
            text=heading,
            font_name=theme.title_font,
            font_size=18,
            color=bar_color,
            bold=True,
        )

        # Thin heading divider
        _add_rect(
            slide,
            left_pos + Inches(0.32),
            card_top + Inches(0.80),
            col_w - Inches(0.64),
            Inches(0.015),
            theme.card_border,
        )

        _populate_bullets(
            slide,
            left_pos + Inches(0.32),
            card_top + Inches(1.02),
            col_w - Inches(0.64),
            card_h - Inches(1.30),
            points,
            theme,
            font_size=_fit_bullet_size(points, base=15, min_size=12),
            space_after_pt=14,
        )

    if include_notes:
        _add_speaker_notes(slide, slide_data.speaker_notes)


def _build_stats_slide(
    prs: Presentation,
    slide_data: SlideContent,
    deck_title: str,
    total_slides: int,
    theme: ThemePalette,
    include_notes: bool,
) -> None:
    """Metric / KPI highlight cards with supporting bullets underneath."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_slide_chrome(slide, slide_data, deck_title, total_slides, theme)

    stats = slide_data.stats[:3]
    num_stats = max(len(stats), 1)
    gap = Inches(0.38)
    stat_w = (CONTENT_WIDTH - gap * (num_stats - 1)) / num_stats
    stat_top = Inches(2.05)
    stat_h = Inches(2.25)

    for idx, stat in enumerate(stats):
        x = MARGIN_LEFT + idx * (stat_w + gap)
        _add_rect(
            slide,
            x,
            stat_top,
            stat_w,
            stat_h,
            theme.card_bg,
            border_color=theme.card_border,
            rounded=True,
        )
        _add_rect(slide, x, stat_top, stat_w, Inches(0.10), theme.accent)

        val_size = 40 if len(stat.value) <= 7 else (32 if len(stat.value) <= 10 else 26)
        _add_textbox(
            slide,
            x + Inches(0.25),
            stat_top + Inches(0.38),
            stat_w - Inches(0.50),
            Inches(0.95),
            text=stat.value,
            font_name=theme.title_font,
            font_size=val_size,
            color=theme.accent,
            bold=True,
            align=PP_ALIGN.CENTER,
            valign=MSO_ANCHOR.MIDDLE,
        )
        _add_textbox(
            slide,
            x + Inches(0.28),
            stat_top + Inches(1.36),
            stat_w - Inches(0.56),
            Inches(0.70),
            text=stat.label,
            font_name=theme.body_font,
            font_size=13,
            color=theme.text_dark,
            align=PP_ALIGN.CENTER,
            valign=MSO_ANCHOR.TOP,
            line_spacing=1.2,
        )

    # Supporting takeaways below the KPI cards
    if slide_data.bullet_points:
        notes_top = Inches(4.62)
        notes_h = Inches(1.96)
        _add_rect(
            slide,
            MARGIN_LEFT,
            notes_top,
            CONTENT_WIDTH,
            notes_h,
            theme.card_bg,
            border_color=theme.card_border,
            rounded=True,
        )
        _add_rect(slide, MARGIN_LEFT, notes_top + Inches(0.22), Inches(0.09), notes_h - Inches(0.44), theme.accent)
        _populate_bullets(
            slide,
            MARGIN_LEFT + Inches(0.40),
            notes_top + Inches(0.24),
            CONTENT_WIDTH - Inches(0.72),
            notes_h - Inches(0.42),
            slide_data.bullet_points[:3],
            theme,
            font_size=14,
            space_after_pt=10,
        )

    if include_notes:
        _add_speaker_notes(slide, slide_data.speaker_notes)


def _build_quote_highlight_slide(
    prs: Presentation,
    slide_data: SlideContent,
    deck_title: str,
    total_slides: int,
    theme: ThemePalette,
    include_notes: bool,
) -> None:
    """Editorial callout card highlighting a memorable principle or quote."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_slide_chrome(slide, slide_data, deck_title, total_slides, theme)

    box_top = Inches(2.06)
    box_h = Inches(2.40) if slide_data.bullet_points else Inches(3.80)
    _add_rect(
        slide,
        MARGIN_LEFT,
        box_top,
        CONTENT_WIDTH,
        box_h,
        theme.accent_soft if not theme.is_dark else theme.card_bg,
        border_color=theme.accent,
        border_pt=1.25,
        rounded=True,
    )
    # Oversized decorative quote mark
    _add_textbox(
        slide,
        MARGIN_LEFT + Inches(0.28),
        box_top + Inches(0.05),
        Inches(1.0),
        Inches(0.95),
        text="“",
        font_name="Georgia",
        font_size=72,
        color=theme.accent,
        bold=True,
    )

    highlight = slide_data.highlight_text or slide_data.subtitle or slide_data.title
    hl_size = 24 if len(highlight) <= 105 else (20 if len(highlight) <= 165 else 17)
    _add_textbox(
        slide,
        MARGIN_LEFT + Inches(1.05),
        box_top + Inches(0.35),
        CONTENT_WIDTH - Inches(1.55),
        box_h - Inches(0.70),
        text=highlight,
        font_name=theme.title_font,
        font_size=hl_size,
        color=theme.text_dark if theme.is_dark else theme.primary,
        italic=True,
        valign=MSO_ANCHOR.MIDDLE,
        line_spacing=1.32,
    )

    if slide_data.bullet_points:
        _populate_bullets(
            slide,
            MARGIN_LEFT + Inches(0.20),
            Inches(4.78),
            CONTENT_WIDTH - Inches(0.40),
            Inches(1.85),
            slide_data.bullet_points[:3],
            theme,
            font_size=15,
            space_after_pt=12,
        )

    if include_notes:
        _add_speaker_notes(slide, slide_data.speaker_notes)


def _build_conclusion_slide(
    prs: Presentation,
    slide_data: SlideContent,
    deck_title: str,
    total_slides: int,
    theme: ThemePalette,
    include_notes: bool,
) -> None:
    """Elevated summary / key takeaways closing slide with numbered items."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_slide_chrome(slide, slide_data, deck_title, total_slides, theme)

    # Numbered takeaway cards
    items = slide_data.bullet_points[:5]
    if not items and slide_data.subtitle:
        items = [slide_data.subtitle]

    start_top = Inches(2.02)
    available_h = Inches(4.55)
    gap = Inches(0.18)
    count = max(len(items), 1)
    row_h = min(Inches(0.95), (available_h - gap * (count - 1)) / count)

    for idx, item in enumerate(items):
        y = start_top + idx * (row_h + gap)
        _add_rect(
            slide,
            MARGIN_LEFT,
            y,
            CONTENT_WIDTH,
            row_h,
            theme.card_bg,
            border_color=theme.card_border,
            rounded=True,
        )
        # Number badge on left
        badge_w = Inches(0.62)
        badge = _add_rect(
            slide,
            MARGIN_LEFT + Inches(0.18),
            y + (row_h - Inches(0.48)) / 2,
            badge_w,
            Inches(0.48),
            theme.accent,
            rounded=True,
        )
        btf = badge.text_frame
        btf.vertical_anchor = MSO_ANCHOR.MIDDLE
        bp = btf.paragraphs[0]
        bp.alignment = PP_ALIGN.CENTER
        brun = bp.add_run()
        brun.text = f"0{idx + 1}"
        brun.font.name = theme.body_font
        brun.font.size = Pt(13)
        brun.font.bold = True
        brun.font.color.rgb = _rgb("#FFFFFF")

        _add_textbox(
            slide,
            MARGIN_LEFT + Inches(1.02),
            y + Inches(0.05),
            CONTENT_WIDTH - Inches(1.30),
            row_h - Inches(0.10),
            text=item,
            font_name=theme.body_font,
            font_size=15 if len(item) <= 95 else 13,
            color=theme.text_dark,
            valign=MSO_ANCHOR.MIDDLE,
            line_spacing=1.2,
        )

    if include_notes:
        _add_speaker_notes(slide, slide_data.speaker_notes)


# ---------------------------------------------------------------------------
# Main Public Builder Function
# ---------------------------------------------------------------------------

def build_pptx_bytes(
    content: PresentationContent,
    audience: str,
    style: str,
    include_notes: bool = True,
) -> bytes:
    """Build a styled PowerPoint deck and return its raw `.pptx` bytes."""
    theme = get_theme(style)
    prs = Presentation()
    prs.slide_width = SLIDE_WIDTH
    prs.slide_height = SLIDE_HEIGHT

    # Set PowerPoint document metadata
    prs.core_properties.title = content.presentation_title
    prs.core_properties.subject = f"{audience} — {style}"
    prs.core_properties.author = "AI Presentation Generator"
    prs.core_properties.comments = "Generated with Google Gemini and python-pptx."

    total_slides = content.total_slides()

    # Slide 1: Title Slide
    _build_title_slide(prs, content, audience, style, theme, include_notes)

    # Slides 2..N: Content Slides mapped by layout_type
    for slide_data in content.slides:
        layout = slide_data.layout_type
        if layout == "two_column" and slide_data.right_points:
            _build_two_column_slide(
                prs, slide_data, content.presentation_title, total_slides, theme, include_notes
            )
        elif layout == "stats" and slide_data.stats:
            _build_stats_slide(
                prs, slide_data, content.presentation_title, total_slides, theme, include_notes
            )
        elif layout == "quote_highlight" and slide_data.highlight_text:
            _build_quote_highlight_slide(
                prs, slide_data, content.presentation_title, total_slides, theme, include_notes
            )
        elif layout == "conclusion":
            _build_conclusion_slide(
                prs, slide_data, content.presentation_title, total_slides, theme, include_notes
            )
        else:
            _build_bullets_slide(
                prs, slide_data, content.presentation_title, total_slides, theme, include_notes
            )

    buffer = io.BytesIO()
    prs.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()
