"""Google Gemini API service using the latest `google-genai` SDK.

Security note:
- The API key is loaded exclusively from environment variables / `.env`.
- It is never hardcoded, logged, returned to the UI, or leaked in error messages.
"""

from __future__ import annotations

import os
from pathlib import Path

from dotenv import load_dotenv
from google import genai
from google.genai import errors, types
from pydantic import ValidationError

from models import PresentationContent, SlideContent

# Load `.env` from the project root regardless of the current working directory.
PROJECT_ROOT = Path(__file__).resolve().parent
load_dotenv(dotenv_path=PROJECT_ROOT / ".env", override=False)

# Default model alias points to the current Gemini Flash model.
# Users can override this via GEMINI_MODEL in their `.env` file.
DEFAULT_MODEL = "gemini-flash-latest"

RECOMMENDED_MODELS: list[str] = [
    "gemini-flash-latest",
    "gemini-4-hydrogen",
    "gemini-3.5-flash-lite",
]

# Placeholder values we refuse to treat as real API keys.
_PLACEHOLDER_KEYS = {
    "",
    "your_gemini_api_key_here",
    "your_api_key_here",
    "paste_your_key_here",
    "replace_me",
}


class PresentationGenerationError(Exception):
    """User-friendly error raised when slide generation fails."""


# ---------------------------------------------------------------------------
# API Key & Model Helpers
# ---------------------------------------------------------------------------

def get_api_key() -> str | None:
    """Return the configured Gemini API key, or None if missing/placeholder."""
    load_dotenv(dotenv_path=PROJECT_ROOT / ".env", override=False)
    key = os.getenv("GEMINI_API_KEY", "").strip()
    if key.lower() in _PLACEHOLDER_KEYS:
        return None
    return key


def is_api_key_configured() -> bool:
    """Check whether a non-empty, non-placeholder API key is available."""
    return get_api_key() is not None


def get_default_model() -> str:
    """Return the default Gemini model from `.env` or fall back safely."""
    load_dotenv(dotenv_path=PROJECT_ROOT / ".env", override=False)
    return os.getenv("GEMINI_MODEL", DEFAULT_MODEL).strip() or DEFAULT_MODEL


def get_model_choices() -> list[str]:
    """Return selectable model names including any custom `.env` override."""
    default_model = get_default_model()
    choices = list(RECOMMENDED_MODELS)
    if default_model not in choices:
        choices.insert(0, default_model)
    return choices


def _redact_secret(text: str, secret: str | None) -> str:
    """Ensure the API key never accidentally appears in any error text."""
    if not secret:
        return text
    return text.replace(secret, "[REDACTED]")


# ---------------------------------------------------------------------------
# Prompt Construction
# ---------------------------------------------------------------------------

def _build_system_instruction(audience: str, style: str) -> str:
    """Create the system instruction guiding Gemini to act as a deck designer."""
    return (
        "You are an expert presentation strategist and executive slide designer. "
        "Your job is to create clear, scannable, well-paced PowerPoint slide content "
        "tailored to the audience and presentation style.\n\n"
        f"Target audience: {audience}\n"
        f"Presentation style: {style}\n\n"
        "Design rules:\n"
        "1. Keep every slide concise and visual — avoid walls of text.\n"
        "2. Bullet points must be punchy (ideally under 15 words each). "
        "Prefer 'Key Theme: brief explanation' format where natural.\n"
        "3. Vary `layout_type` across slides for engaging storytelling: mix "
        "'bullets', 'two_column', 'stats', and 'quote_highlight', and use "
        "'conclusion' only for the very last slide.\n"
        "4. Populate fields that match the chosen `layout_type`:\n"
        "   - 'bullets' / 'conclusion': 3-5 items in `bullet_points`.\n"
        "   - 'two_column': set `left_heading`, `right_heading`, 2-4 items in "
        "`bullet_points` (left column), and 2-4 items in `right_points` (right column).\n"
        "   - 'stats': provide 2-3 crisp items in `stats` (plus optional 2-3 short "
        "takeaways in `bullet_points`). Do NOT fabricate fake precise research statistics; "
        "use well-known facts, conceptual targets, timelines, or clearly label illustrative figures.\n"
        "   - 'quote_highlight': put one memorable insight or principle in `highlight_text` "
        "and 2-3 short supporting points in `bullet_points`.\n"
        "5. Include practical, natural presenter `speaker_notes` (2-4 sentences) on every slide.\n"
        "6. Maintain a logical narrative arc: context/overview -> core ideas -> "
        "examples/comparison/metrics -> actionable conclusion."
    )


def _build_user_prompt(
    topic: str,
    num_slides: int,
    audience: str,
    style: str,
    additional_notes: str = "",
) -> str:
    """Create the user prompt specifying the exact slide count and topic."""
    content_slides = num_slides - 1
    notes_block = ""
    if additional_notes.strip():
        notes_block = (
            f"\nAdditional user instructions:\n{additional_notes.strip()}\n"
        )

    return (
        f"Create a complete presentation about: \"{topic.strip()}\"\n"
        f"Target audience: {audience}\n"
        f"Presentation style: {style}\n"
        f"Total slides required: {num_slides} "
        f"(1 Title Slide + EXACTLY {content_slides} content slides in `slides`).\n"
        f"Number the content slides sequentially starting at slide_number = 2 "
        f"up to slide_number = {num_slides}.\n"
        f"Make slide {num_slides} (the final item) use layout_type = 'conclusion'.\n"
        f"{notes_block}"
        "Return only valid JSON matching the provided schema."
    )


# ---------------------------------------------------------------------------
# Response Normalization
# ---------------------------------------------------------------------------

def _normalize_presentation(
    presentation: PresentationContent,
    expected_total_slides: int,
) -> PresentationContent:
    """Clean up minor inconsistencies so the PPTX builder always succeeds."""
    expected_content_slides = expected_total_slides - 1
    slides = list(presentation.slides[:expected_content_slides])

    normalized: list[SlideContent] = []
    for index, slide in enumerate(slides, start=2):
        layout = slide.layout_type
        bullets = [b.strip() for b in slide.bullet_points if b and b.strip()]
        right_points = [p.strip() for p in slide.right_points if p and p.strip()]
        stats = [s for s in slide.stats if s.value.strip() and s.label.strip()]
        highlight = slide.highlight_text.strip()

        # Gracefully fall back if a specialized layout lacks its required data.
        if layout == "two_column" and not right_points:
            if len(bullets) >= 4:
                midpoint = len(bullets) // 2
                right_points = bullets[midpoint:]
                bullets = bullets[:midpoint]
            else:
                layout = "bullets"
        elif layout == "stats" and not stats:
            layout = "bullets"
        elif layout == "quote_highlight" and not highlight:
            layout = "bullets"

        # Guarantee at least one bullet when using bullet-based layouts.
        if layout in ("bullets", "conclusion") and not bullets and slide.subtitle.strip():
            bullets = [slide.subtitle.strip()]

        normalized.append(
            SlideContent(
                slide_number=index,
                title=slide.title.strip() or f"Slide {index}",
                subtitle=slide.subtitle.strip(),
                layout_type=layout,
                bullet_points=bullets,
                left_heading=slide.left_heading.strip() or "Key Points",
                right_heading=slide.right_heading.strip() or "Considerations",
                right_points=right_points,
                stats=stats[:3],
                highlight_text=highlight,
                speaker_notes=slide.speaker_notes.strip(),
            )
        )

    return PresentationContent(
        presentation_title=presentation.presentation_title.strip() or "Presentation",
        subtitle=presentation.subtitle.strip(),
        slides=normalized,
    )


# ---------------------------------------------------------------------------
# Main Public Function
# ---------------------------------------------------------------------------

def generate_presentation_content(
    topic: str,
    num_slides: int,
    audience: str,
    style: str,
    additional_notes: str = "",
    model_name: str | None = None,
) -> PresentationContent:
    """Call Google Gemini via `google-genai` and return structured slide data.

    Raises:
        PresentationGenerationError: With a clear, beginner-friendly message
        if the API key is missing, the request fails, or output is invalid.
    """
    api_key = get_api_key()
    if not api_key:
        raise PresentationGenerationError(
            "Gemini API key not found. Please add your real key to the `.env` file "
            "as `GEMINI_API_KEY=your_key_here` and try again."
        )

    chosen_model = (model_name or get_default_model()).strip()

    try:
        client = genai.Client(
    api_key=api_key,
    http_options=types.HttpOptions(api_version="v1beta")
)
        response = client.models.generate_content(
            model=chosen_model,
            contents=_build_user_prompt(
                topic=topic,
                num_slides=num_slides,
                audience=audience,
                style=style,
                additional_notes=additional_notes,
            ),
            config=types.GenerateContentConfig(
                system_instruction=_build_system_instruction(audience, style),
                response_mime_type="application/json",
                response_schema=PresentationContent,
                temperature=0.6,
            ),
        )
    except errors.APIError as exc:
        status_code = getattr(exc, "code", None)
        safe_msg = _redact_secret(str(exc), api_key)

        if status_code in (401, 403):
            raise PresentationGenerationError(
                "Authentication failed. Please check that your `GEMINI_API_KEY` in `.env` "
                "is valid and has access to the Gemini API."
            ) from None
        if status_code == 404:
            raise PresentationGenerationError(
                f"Model `{chosen_model}` was not found or is unavailable for your key. "
                "Try switching the model in the sidebar or updating `GEMINI_MODEL` in `.env`."
            ) from None
        if status_code == 429:
            raise PresentationGenerationError(
                "Rate limit or quota exceeded on your Gemini API key. "
                "Please wait a moment and try again, or choose a lighter model."
            ) from None
        raise PresentationGenerationError(
            f"Gemini API error (HTTP {status_code}): {safe_msg}"
        ) from None
    except Exception as exc:
        safe_msg = _redact_secret(str(exc), api_key)
        if "timeout" in safe_msg.lower() or "connect" in safe_msg.lower():
            raise PresentationGenerationError(
                "Network error while contacting the Gemini API. "
                "Please check your internet connection and try again."
            ) from None
        raise PresentationGenerationError(
            f"Unexpected error while generating slides: {safe_msg}"
        ) from None

    # Parse structured JSON output into our Pydantic model.
    parsed = getattr(response, "parsed", None)
    if isinstance(parsed, PresentationContent):
        presentation = parsed
    else:
        raw_text = (getattr(response, "text", None) or "").strip()
        if not raw_text:
            raise PresentationGenerationError(
                "Gemini returned an empty response. Please try again with a clearer topic."
            )
        try:
            presentation = PresentationContent.model_validate_json(raw_text)
        except ValidationError as exc:
            raise PresentationGenerationError(
                f"Gemini returned data in an unexpected format. Please try again. ({exc.error_count()} validation issue(s))"
            ) from None

    if not presentation.slides:
        raise PresentationGenerationError(
            "No slides were generated. Please try rephrasing your topic."
        )

    return _normalize_presentation(presentation, expected_total_slides=num_slides)
