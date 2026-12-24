"""AI Presentation Generator — Streamlit Web Application.

Uses:
- Google Gemini API (`google-genai` SDK) for structured slide generation
- `python-pptx` for building themed widescreen (16:9) PowerPoint decks
- `python-dotenv` for loading `GEMINI_API_KEY` securely from `.env`
"""

from __future__ import annotations

import html
import streamlit as st

from gemini_service import (
    PresentationGenerationError,
    generate_presentation_content,
    get_default_model,
    get_model_choices,
    is_api_key_configured,
)
from models import (
    AUDIENCE_OPTIONS,
    DEFAULT_SLIDES,
    EXAMPLE_TOPICS,
    MAX_NOTES_LENGTH,
    MAX_SLIDES,
    MAX_TOPIC_LENGTH,
    STYLE_OPTIONS,
    PresentationContent,
    sanitize_filename,
    validate_inputs,
)
from ppt_builder import ThemePalette, build_pptx_bytes, get_theme

# ---------------------------------------------------------------------------
# Page Configuration & Styling
# ---------------------------------------------------------------------------

st.set_page_config(
    page_title="AI Presentation Generator",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

CUSTOM_CSS = """
<style>
    .block-container {
        padding-top: 1.5rem;
        padding-bottom: 3rem;
        max-width: 1120px;
    }
    .hero-banner {
        background: linear-gradient(135deg, #0F2747 0%, #1D4ED8 60%, #0EA5E9 100%);
        padding: 1.75rem 2rem;
        border-radius: 16px;
        color: #FFFFFF;
        margin-bottom: 1.4rem;
        box-shadow: 0 10px 28px rgba(15, 39, 71, 0.16);
    }
    .hero-banner h1 {
        color: #FFFFFF !important;
        font-size: 2rem;
        font-weight: 800;
        margin: 0 0 0.4rem 0;
        letter-spacing: -0.02em;
    }
    .hero-banner p {
        color: #E0F2FE;
        font-size: 1.02rem;
        margin: 0;
    }
    .status-pill {
        display: inline-block;
        padding: 0.3rem 0.7rem;
        border-radius: 999px;
        font-size: 0.82rem;
        font-weight: 600;
        margin-bottom: 0.4rem;
    }
    .status-ok {
        background-color: #DCFCE7;
        color: #166534;
    }
    .status-missing {
        background-color: #FEF3C7;
        color: #92400E;
    }
    .swatch-row {
        display: flex;
        gap: 6px;
        margin-top: 0.4rem;
        margin-bottom: 0.7rem;
    }
    .swatch {
        height: 18px;
        flex: 1;
        border-radius: 4px;
        border: 1px solid rgba(128, 128, 128, 0.25);
    }
    .slide-card {
        border-radius: 14px;
        overflow: hidden;
        margin-bottom: 1.15rem;
        box-shadow: 0 6px 18px rgba(15, 23, 42, 0.08);
    }
    .metric-card {
        background: rgba(148, 163, 184, 0.08);
        border: 1px solid rgba(148, 163, 184, 0.22);
        border-radius: 12px;
        padding: 0.85rem 1rem;
    }
</style>
"""

st.markdown(CUSTOM_CSS, unsafe_allow_html=True)


# ---------------------------------------------------------------------------
# Session State Initialization
# ---------------------------------------------------------------------------

def _init_state() -> None:
    defaults = {
        "topic_input": "",
        "presentation": None,
        "deck_audience": AUDIENCE_OPTIONS[0],
        "deck_style": STYLE_OPTIONS[0],
        "deck_include_notes": True,
        "deck_model": get_default_model(),
    }
    for key, value in defaults.items():
        if key not in st.session_state:
            st.session_state[key] = value


def _set_example_topic(topic: str) -> None:
    st.session_state["topic_input"] = topic


# ---------------------------------------------------------------------------
# Visual Slide Preview Helpers (HTML matching the chosen PPTX theme)
# ---------------------------------------------------------------------------

def _render_theme_swatch(theme: ThemePalette) -> None:
    colors = [theme.hero_bg, theme.primary, theme.accent, theme.bg]
    swatches = "".join(
        f'<div class="swatch" style="background:{c};" title="{html.escape(c)}"></div>'
        for c in colors
    )
    st.markdown(f'<div class="swatch-row">{swatches}</div>', unsafe_allow_html=True)


def _render_title_preview(
    content: PresentationContent,
    audience: str,
    style: str,
    theme: ThemePalette,
) -> None:
    title = html.escape(content.presentation_title)
    subtitle = html.escape(content.subtitle)
    aud = html.escape(audience)
    sty = html.escape(style)

    card_html = f"""
    <div class="slide-card" style="
        background:{theme.hero_bg};
        border-right:16px solid {theme.hero_shape};
        padding:2rem 2.2rem;
        color:{theme.hero_text};
    ">
        <div style="
            display:inline-block;
            background:{theme.accent};
            color:#FFFFFF;
            padding:4px 12px;
            border-radius:999px;
            font-size:0.72rem;
            font-weight:700;
            letter-spacing:0.06em;
            margin-bottom:0.9rem;
        ">{sty.upper()} &bull; SLIDE 1</div>
        <div style="font-size:1.7rem;font-weight:800;line-height:1.2;margin-bottom:0.55rem;">
            {title}
        </div>
        <div style="font-size:1.0rem;color:{theme.hero_muted};margin-bottom:1.1rem;">
            {subtitle}
        </div>
        <div style="
            width:72px;height:4px;background:{theme.accent};margin-bottom:0.7rem;border-radius:2px;
        "></div>
        <div style="font-size:0.82rem;color:{theme.hero_muted};">
            Audience: {aud} &nbsp;|&nbsp; {content.total_slides()} Slides
        </div>
    </div>
    """
    st.markdown(card_html, unsafe_allow_html=True)


def _format_bullets_html(items: list[str], theme: ThemePalette) -> str:
    rows = []
    for item in items:
        safe = html.escape(item)
        colon = item.find(":")
        if 1 < colon <= 42 and colon < len(item) - 1:
            lead = html.escape(item[: colon + 1])
            rest = html.escape(item[colon + 1 :])
            lead_color = theme.text_dark if theme.is_dark else theme.primary
            content = f'<strong style="color:{lead_color};">{lead}</strong>{rest}'
        else:
            content = safe
        rows.append(
            f'<li style="margin-bottom:0.42rem;color:{theme.text_dark};">{content}</li>'
        )
    return f'<ul style="margin:0.35rem 0 0 1.1rem;padding:0;">{"".join(rows)}</ul>'


def _render_slide_preview(
    slide_data,
    theme: ThemePalette,
    total_slides: int,
) -> None:
    title = html.escape(slide_data.title)
    subtitle = html.escape(slide_data.subtitle)
    layout_label = html.escape(slide_data.layout_type.replace("_", " ").upper())
    title_color = theme.text_dark if theme.is_dark else theme.primary

    # Build layout-specific inner body HTML
    layout = slide_data.layout_type
    if layout == "two_column" and slide_data.right_points:
        left_h = html.escape(slide_data.left_heading or "Key Points")
        right_h = html.escape(slide_data.right_heading or "Considerations")
        body_html = f"""
        <div style="display:grid;grid-template-columns:1fr 1fr;gap:0.9rem;">
            <div style="background:{theme.card_bg};border:1px solid {theme.card_border};
                        border-top:4px solid {title_color};border-radius:10px;padding:0.85rem 1rem;">
                <div style="font-weight:700;color:{title_color};margin-bottom:0.3rem;">{left_h}</div>
                {_format_bullets_html(slide_data.bullet_points, theme)}
            </div>
            <div style="background:{theme.card_bg};border:1px solid {theme.card_border};
                        border-top:4px solid {theme.accent};border-radius:10px;padding:0.85rem 1rem;">
                <div style="font-weight:700;color:{theme.accent};margin-bottom:0.3rem;">{right_h}</div>
                {_format_bullets_html(slide_data.right_points, theme)}
            </div>
        </div>
        """
    elif layout == "stats" and slide_data.stats:
        stat_cards = "".join(
            f"""
            <div style="background:{theme.card_bg};border:1px solid {theme.card_border};
                        border-top:4px solid {theme.accent};border-radius:10px;
                        padding:0.9rem;text-align:center;">
                <div style="font-size:1.75rem;font-weight:800;color:{theme.accent};">
                    {html.escape(s.value)}
                </div>
                <div style="font-size:0.84rem;color:{theme.text_dark};margin-top:0.2rem;">
                    {html.escape(s.label)}
                </div>
            </div>
            """
            for s in slide_data.stats[:3]
        )
        cols = max(len(slide_data.stats[:3]), 1)
        extra_bullets = ""
        if slide_data.bullet_points:
            extra_bullets = f"""
            <div style="background:{theme.card_bg};border:1px solid {theme.card_border};
                        border-left:4px solid {theme.accent};border-radius:8px;
                        padding:0.65rem 1rem;margin-top:0.8rem;">
                {_format_bullets_html(slide_data.bullet_points[:3], theme)}
            </div>
            """
        body_html = (
            f'<div style="display:grid;grid-template-columns:repeat({cols},1fr);gap:0.8rem;">'
            f'{stat_cards}</div>{extra_bullets}'
        )
    elif layout == "quote_highlight" and slide_data.highlight_text:
        hl_bg = theme.card_bg if theme.is_dark else theme.accent_soft
        extra = (
            f'<div style="margin-top:0.75rem;">{_format_bullets_html(slide_data.bullet_points[:3], theme)}</div>'
            if slide_data.bullet_points
            else ""
        )
        body_html = f"""
        <div style="background:{hl_bg};border:1.5px solid {theme.accent};
                    border-radius:10px;padding:1.1rem 1.3rem;">
            <span style="font-family:Georgia,serif;font-size:2rem;font-weight:700;
                         color:{theme.accent};line-height:1;">&ldquo;</span>
            <span style="font-size:1.08rem;font-style:italic;color:{title_color};">
                {html.escape(slide_data.highlight_text)}
            </span>
        </div>
        {extra}
        """
    elif layout == "conclusion":
        cards = "".join(
            f"""
            <div style="display:flex;align-items:center;gap:0.8rem;
                        background:{theme.card_bg};border:1px solid {theme.card_border};
                        border-radius:9px;padding:0.65rem 0.9rem;margin-bottom:0.5rem;">
                <div style="background:{theme.accent};color:#FFFFFF;font-weight:700;
                            font-size:0.78rem;padding:4px 9px;border-radius:6px;flex-shrink:0;">
                    0{idx}
                </div>
                <div style="color:{theme.text_dark};font-size:0.94rem;">
                    {html.escape(item)}
                </div>
            </div>
            """
            for idx, item in enumerate(slide_data.bullet_points[:5], start=1)
        )
        body_html = cards or f'<p style="color:{theme.text_dark};">{subtitle}</p>'
    else:
        body_html = f"""
        <div style="background:{theme.card_bg};border:1px solid {theme.card_border};
                    border-left:5px solid {theme.accent};border-radius:10px;padding:0.9rem 1.2rem;">
            {_format_bullets_html(slide_data.bullet_points, theme)}
        </div>
        """

    subtitle_html = (
        f'<div style="font-size:0.88rem;color:{theme.text_muted};margin-bottom:0.85rem;">{subtitle}</div>'
        if subtitle
        else ""
    )

    notes_html = ""
    if slide_data.speaker_notes:
        notes_html = (
            f'<div style="margin-top:0.75rem;padding-top:0.55rem;'
            f'border-top:1px dashed {theme.card_border};font-size:0.8rem;color:{theme.text_muted};">'
            f'<strong>Speaker notes:</strong> {html.escape(slide_data.speaker_notes)}</div>'
        )

    card_html = f"""
    <div class="slide-card" style="
        background:{theme.bg};
        border:1px solid {theme.card_border};
        border-top:6px solid {theme.accent};
        padding:1.25rem 1.45rem;
    ">
        <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:0.4rem;">
            <span style="
                background:{theme.accent_soft};
                color:{theme.accent if theme.is_dark else theme.primary};
                padding:3px 9px;border-radius:999px;font-size:0.7rem;font-weight:700;
            ">SLIDE {slide_data.slide_number} / {total_slides} &bull; {layout_label}</span>
        </div>
        <div style="font-size:1.22rem;font-weight:800;color:{title_color};margin-bottom:0.18rem;">
            {title}
        </div>
        {subtitle_html}
        {body_html}
        {notes_html}
    </div>
    """
    st.markdown(card_html, unsafe_allow_html=True)


# ---------------------------------------------------------------------------
# Sidebar Controls
# ---------------------------------------------------------------------------

def _render_sidebar() -> tuple[int, str, str, str, bool]:
    with st.sidebar:
        st.markdown("## Presentation Settings")

        # Secure API key status indicator (never reveals the key!)
        if is_api_key_configured():
            st.markdown(
                '<span class="status-pill status-ok">● Gemini API Key Configured</span>',
                unsafe_allow_html=True,
            )
        else:
            st.markdown(
                '<span class="status-pill status-missing">● API Key Missing (.env)</span>',
                unsafe_allow_html=True,
            )
            st.caption(
                "Add `GEMINI_API_KEY=your_key` to the `.env` file in the project folder, "
                "then click Generate."
            )

        st.divider()

        num_slides = st.slider(
            "Number of Slides",
            min_value=3,
            max_value=MAX_SLIDES,
            value=DEFAULT_SLIDES,
            help="Total slides including the Title Slide (Slide 1).",
        )

        audience_choice = st.selectbox(
            "Target Audience",
            options=AUDIENCE_OPTIONS,
            index=0,
        )
        if audience_choice == "Custom...":
            audience = st.text_input(
                "Specify Custom Audience",
                placeholder="e.g., High school biology teachers",
                max_chars=80,
            )
        else:
            audience = audience_choice

        style = st.selectbox(
            "Presentation Style",
            options=STYLE_OPTIONS,
            index=0,
            help="Controls both the tone of the content and the PowerPoint visual theme.",
        )
        _render_theme_swatch(get_theme(style))

        include_notes = st.toggle(
            "Include Speaker Notes",
            value=True,
            help="Adds presenter talking points to every slide inside PowerPoint.",
        )

        with st.expander("Advanced Options"):
            model_choices = get_model_choices()
            default_model = get_default_model()
            model_index = model_choices.index(default_model) if default_model in model_choices else 0
            selected_model = st.selectbox(
                "Gemini Model",
                options=model_choices,
                index=model_index,
                help="Override permanently by setting GEMINI_MODEL in your `.env` file.",
            )

        st.divider()
        st.caption(
            "Keys are loaded strictly from `.env` and never stored in source code."
        )

    return num_slides, audience, style, selected_model, include_notes


# ---------------------------------------------------------------------------
# Main App Layout
# ---------------------------------------------------------------------------

def _render_editor_tab(presentation: PresentationContent) -> None:
    """Allow users to tweak generated text directly before downloading."""
    st.caption(
        "Edit any text below. Changes are automatically saved and reflected "
        "in both the Slide Preview and the downloaded `.pptx` file."
    )

    new_deck_title = st.text_input(
        "Presentation Title",
        value=presentation.presentation_title,
        key="edit_deck_title",
    )
    new_deck_subtitle = st.text_input(
        "Presentation Subtitle",
        value=presentation.subtitle,
        key="edit_deck_subtitle",
    )
    presentation.presentation_title = new_deck_title
    presentation.subtitle = new_deck_subtitle

    for idx, slide in enumerate(presentation.slides):
        label = f"Slide {slide.slide_number}: {slide.title} ({slide.layout_type.replace('_', ' ')})"
        with st.expander(label, expanded=False):
            slide.title = st.text_input(
                "Slide Title", value=slide.title, key=f"s_title_{idx}"
            )
            slide.subtitle = st.text_input(
                "Subtitle / Takeaway", value=slide.subtitle, key=f"s_sub_{idx}"
            )

            bullets_label = (
                "Left Column Points (one per line)"
                if slide.layout_type == "two_column"
                else "Bullet Points (one per line)"
            )
            bullets_raw = st.text_area(
                bullets_label,
                value="\n".join(slide.bullet_points),
                height=110,
                key=f"s_bullets_{idx}",
            )
            slide.bullet_points = [
                line.strip() for line in bullets_raw.splitlines() if line.strip()
            ]

            if slide.layout_type == "two_column":
                col_a, col_b = st.columns(2)
                with col_a:
                    slide.left_heading = st.text_input(
                        "Left Heading", value=slide.left_heading, key=f"s_lh_{idx}"
                    )
                with col_b:
                    slide.right_heading = st.text_input(
                        "Right Heading", value=slide.right_heading, key=f"s_rh_{idx}"
                    )
                right_raw = st.text_area(
                    "Right Column Points (one per line)",
                    value="\n".join(slide.right_points),
                    height=100,
                    key=f"s_right_{idx}",
                )
                slide.right_points = [
                    line.strip() for line in right_raw.splitlines() if line.strip()
                ]

            if slide.layout_type == "quote_highlight":
                slide.highlight_text = st.text_area(
                    "Highlighted Quote / Key Insight",
                    value=slide.highlight_text,
                    height=80,
                    key=f"s_quote_{idx}",
                )

            slide.speaker_notes = st.text_area(
                "Speaker Notes",
                value=slide.speaker_notes,
                height=80,
                key=f"s_notes_{idx}",
            )


def main() -> None:
    _init_state()

    st.markdown(
        """
        <div class="hero-banner">
            <h1>AI Presentation Generator</h1>
            <p>
                Turn any topic into a structured, designer-themed PowerPoint deck
                powered by <strong>Google Gemini</strong> and <strong>python-pptx</strong>.
            </p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    num_slides, audience, style, selected_model, include_notes = _render_sidebar()

    # Input Card
    st.markdown("### 1. Describe Your Presentation")
    topic = st.text_input(
        "Presentation Topic",
        key="topic_input",
        max_chars=MAX_TOPIC_LENGTH,
        placeholder="e.g., How Generative AI is Transforming Healthcare Diagnostics",
    )

    # Quick-fill example buttons
    st.caption("Try an example topic:")
    example_cols = st.columns(len(EXAMPLE_TOPICS))
    for col, example in zip(example_cols, EXAMPLE_TOPICS):
        with col:
            short_label = example if len(example) <= 28 else example[:26] + "…"
            st.button(
                short_label,
                key=f"ex_{short_label}",
                help=example,
                on_click=_set_example_topic,
                args=(example,),
                width="stretch",
            )

    additional_notes = st.text_area(
        "Additional Instructions (optional)",
        placeholder="e.g., Focus on practical examples, avoid heavy jargon, include a roadmap slide.",
        max_chars=MAX_NOTES_LENGTH,
        height=80,
    )

    action_col, clear_col = st.columns([4, 1])
    with action_col:
        generate_clicked = st.button(
            "Generate Presentation",
            type="primary",
            icon="✨",
            width="stretch",
        )
    with clear_col:
        clear_clicked = st.button(
            "Clear",
            width="stretch",
            disabled=st.session_state["presentation"] is None,
        )

    if clear_clicked:
        st.session_state["presentation"] = None
        st.rerun()

    # Handle Generation
    if generate_clicked:
        validation_errors = validate_inputs(
            topic=topic,
            num_slides=num_slides,
            audience=audience,
            style=style,
            additional_notes=additional_notes,
        )
        if validation_errors:
            for err in validation_errors:
                st.warning(err)
        elif not is_api_key_configured():
            st.error(
                "Gemini API key is missing. Open the `.env` file in your project folder, "
                "set `GEMINI_API_KEY=your_actual_api_key`, and try again."
            )
        else:
            with st.spinner(
                f"Designing {num_slides} {style} slides for {audience} with Gemini..."
            ):
                try:
                    deck = generate_presentation_content(
                        topic=topic,
                        num_slides=num_slides,
                        audience=audience,
                        style=style,
                        additional_notes=additional_notes,
                        model_name=selected_model,
                    )
                except PresentationGenerationError as exc:
                    st.error(str(exc))
                else:
                    st.session_state["presentation"] = deck
                    st.session_state["deck_audience"] = audience
                    st.session_state["deck_style"] = style
                    st.session_state["deck_include_notes"] = include_notes
                    st.session_state["deck_model"] = selected_model
                    st.success(
                        f"Generated **{deck.total_slides()} slides** successfully! "
                        "Preview, edit if you like, and download your `.pptx` below."
                    )

    # Display Generated Presentation
    presentation: PresentationContent | None = st.session_state["presentation"]
    if presentation is not None:
        st.divider()
        st.markdown("### 2. Preview, Customize & Download")

        active_style = st.session_state["deck_style"]
        active_audience = st.session_state["deck_audience"]
        active_notes = include_notes
        theme = get_theme(active_style)

        # Summary metrics row
        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Total Slides", presentation.total_slides())
        m2.metric("Visual Theme", active_style)
        m3.metric("Audience", active_audience if len(active_audience) <= 20 else active_audience[:18] + "…")
        m4.metric("Est. Word Count", f"{presentation.total_words():,}")

        # Build PPTX bytes live so any inline edits are included immediately
        try:
            pptx_bytes = build_pptx_bytes(
                content=presentation,
                audience=active_audience,
                style=active_style,
                include_notes=active_notes,
            )
            file_name = sanitize_filename(presentation.presentation_title)
            st.download_button(
                label=f"Download PowerPoint ({file_name})",
                data=pptx_bytes,
                file_name=file_name,
                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                type="primary",
                icon="📥",
                width="stretch",
            )
        except Exception as exc:
            st.error(f"Could not build the PowerPoint file: {exc}")

        # Preview / Edit / JSON tabs
        preview_tab, edit_tab, json_tab = st.tabs(
            ["Slide Preview", "Edit Slides", "Structured JSON"]
        )

        with preview_tab:
            _render_title_preview(presentation, active_audience, active_style, theme)
            total = presentation.total_slides()
            for slide_data in presentation.slides:
                _render_slide_preview(slide_data, theme, total)

        with edit_tab:
            _render_editor_tab(presentation)

        with json_tab:
            st.caption(
                f"Structured JSON generated by `{st.session_state['deck_model']}` "
                "using Pydantic schema validation."
            )
            st.json(presentation.model_dump())


if __name__ == "__main__":
    main()
