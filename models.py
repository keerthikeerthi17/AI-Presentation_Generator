"""Data models, constants, and input validation helpers.

This module defines:
- Pydantic schemas used for structured output from the Google Gemini API.
- User-facing dropdown options (audiences, presentation styles).
- Input validation and filename sanitization helpers.
"""

from __future__ import annotations

import re
from typing import Literal

from pydantic import BaseModel, Field

# ---------------------------------------------------------------------------
# User-facing options
# ---------------------------------------------------------------------------

AUDIENCE_OPTIONS: list[str] = [
    "Executive / Leadership",
    "Business Professionals",
    "Technical / Engineers",
    "Students / Beginners",
    "Academic / Researchers",
    "Investors / Stakeholders",
    "Customers / General Public",
    "Custom...",
]

STYLE_OPTIONS: list[str] = [
    "Modern Corporate",
    "Minimalist Clean",
    "Creative Bold",
    "Academic Research",
    "Tech Dark",
    "Startup Pitch",
]

MIN_SLIDES = 3
MAX_SLIDES = 20
DEFAULT_SLIDES = 7

MIN_TOPIC_LENGTH = 3
MAX_TOPIC_LENGTH = 200
MAX_NOTES_LENGTH = 1000

EXAMPLE_TOPICS: list[str] = [
    "The Future of Renewable Energy in Smart Cities",
    "Introduction to Machine Learning for Beginners",
    "Cybersecurity Best Practices for Remote Teams",
    "Scaling a SaaS Startup from Zero to Series A",
]


# ---------------------------------------------------------------------------
# Structured output schemas (passed directly to Gemini response_schema)
# ---------------------------------------------------------------------------

class StatItem(BaseModel):
    """A single metric or highlight number shown on a 'stats' slide."""

    value: str = Field(
        description=(
            "Short highlight figure, percentage, ratio, or milestone "
            "(e.g., '85%', '3x', 'Q4 2027', '10M+'). Max 12 characters."
        )
    )
    label: str = Field(
        description=(
            "Brief label explaining what the metric represents "
            "(max 8 words). Clarify if a figure is illustrative."
        )
    )


class SlideContent(BaseModel):
    """Structured content for a single content slide."""

    slide_number: int = Field(
        description="Sequential slide number starting at 2 (slide 1 is the title slide)."
    )
    title: str = Field(
        description="Crisp, engaging slide headline (max 10 words)."
    )
    subtitle: str = Field(
        description="One concise takeaway line summarizing the slide (max 18 words)."
    )
    layout_type: Literal[
        "bullets",
        "two_column",
        "stats",
        "quote_highlight",
        "conclusion",
    ] = Field(
        description=(
            "Visual layout for this slide. Vary layouts across the deck for visual appeal. "
            "Use 'conclusion' only for the final slide."
        )
    )
    bullet_points: list[str] = Field(
        default_factory=list,
        description=(
            "3 to 5 concise bullet points (max 16 words each). "
            "Optionally use 'Key Concept: brief detail' format. "
            "For 'two_column' slides, these populate the LEFT column (2 to 4 items)."
        ),
    )
    left_heading: str = Field(
        default="",
        description="Short heading for the left column (required for 'two_column', else empty).",
    )
    right_heading: str = Field(
        default="",
        description="Short heading for the right column (required for 'two_column', else empty).",
    )
    right_points: list[str] = Field(
        default_factory=list,
        description=(
            "2 to 4 concise bullet points for the RIGHT column "
            "(required for 'two_column', else empty list)."
        ),
    )
    stats: list[StatItem] = Field(
        default_factory=list,
        description=(
            "2 to 3 key metrics or milestone callouts "
            "(required for 'stats' layout, else empty list)."
        ),
    )
    highlight_text: str = Field(
        default="",
        description=(
            "One memorable key insight, principle, or quote "
            "(required for 'quote_highlight', else empty)."
        ),
    )
    speaker_notes: str = Field(
        default="",
        description="Helpful presenter talking points (2 to 4 sentences).",
    )


class PresentationContent(BaseModel):
    """Complete structured deck returned by Gemini."""

    presentation_title: str = Field(
        description="Compelling main title for the title slide (max 12 words)."
    )
    subtitle: str = Field(
        description="Informative subtitle for the title slide (max 20 words)."
    )
    slides: list[SlideContent] = Field(
        description=(
            "List of content slides (excluding the title slide). "
            "Total slides in the final PowerPoint = 1 + len(slides)."
        )
    )

    def total_slides(self) -> int:
        """Return total number of slides including the title slide."""
        return 1 + len(self.slides)

    def total_words(self) -> int:
        """Estimate total visible word count across the presentation."""
        parts: list[str] = [self.presentation_title, self.subtitle]
        for slide in self.slides:
            parts.append(slide.title)
            parts.append(slide.subtitle)
            parts.append(slide.left_heading)
            parts.append(slide.right_heading)
            parts.append(slide.highlight_text)
            parts.extend(slide.bullet_points)
            parts.extend(slide.right_points)
            for stat in slide.stats:
                parts.append(stat.value)
                parts.append(stat.label)
        return sum(len(text.split()) for text in parts if text)


# ---------------------------------------------------------------------------
# Validation & utility helpers
# ---------------------------------------------------------------------------

def validate_inputs(
    topic: str,
    num_slides: int,
    audience: str,
    style: str,
    additional_notes: str = "",
) -> list[str]:
    """Validate user inputs before calling the Gemini API.

    Returns a list of clear, human-readable error messages.
    An empty list means all inputs are valid.
    """
    errors: list[str] = []

    clean_topic = (topic or "").strip()
    if not clean_topic:
        errors.append("Please enter a presentation topic.")
    elif len(clean_topic) < MIN_TOPIC_LENGTH:
        errors.append(
            f"Topic is too short. Please enter at least {MIN_TOPIC_LENGTH} characters."
        )
    elif len(clean_topic) > MAX_TOPIC_LENGTH:
        errors.append(
            f"Topic is too long. Please keep it under {MAX_TOPIC_LENGTH} characters."
        )
    elif not re.search(r"[A-Za-z0-9]", clean_topic):
        errors.append("Topic must contain letters or numbers, not only symbols.")

    if not isinstance(num_slides, int) or isinstance(num_slides, bool):
        errors.append("Number of slides must be a whole number.")
    elif not (MIN_SLIDES <= num_slides <= MAX_SLIDES):
        errors.append(
            f"Number of slides must be between {MIN_SLIDES} and {MAX_SLIDES}."
        )

    clean_audience = (audience or "").strip()
    if not clean_audience:
        errors.append("Please specify a target audience.")

    clean_style = (style or "").strip()
    if not clean_style:
        errors.append("Please select a presentation style.")
    elif clean_style not in STYLE_OPTIONS:
        errors.append(f"Unsupported presentation style: {clean_style}.")

    if additional_notes and len(additional_notes) > MAX_NOTES_LENGTH:
        errors.append(
            f"Additional instructions are too long (max {MAX_NOTES_LENGTH} characters)."
        )

    return errors


def sanitize_filename(title: str, fallback: str = "ai_presentation") -> str:
    """Convert a presentation title into a safe `.pptx` filename."""
    cleaned = re.sub(r"[^A-Za-z0-9\s\-_]", "", (title or "").strip())
    cleaned = re.sub(r"[\s\-]+", "_", cleaned).strip("_").lower()
    if not cleaned:
        cleaned = fallback
    return f"{cleaned[:60]}.pptx"
