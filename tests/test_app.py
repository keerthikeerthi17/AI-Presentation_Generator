"""Automated tests for the AI Presentation Generator.

These tests verify input validation, filename sanitization, structured
Gemini response handling (mocked), and real `.pptx` generation across all
visual themes and slide layouts — without requiring a live API key.
"""

from __future__ import annotations

import io
from pathlib import Path
import sys
from types import SimpleNamespace
from unittest.mock import MagicMock, patch

import pytest
from pptx import Presentation

# Ensure the project root is importable whether users run `pytest` or `python -m pytest`.
PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

import gemini_service
from models import (
    STYLE_OPTIONS,
    PresentationContent,
    SlideContent,
    StatItem,
    sanitize_filename,
    validate_inputs,
)
from ppt_builder import build_pptx_bytes


def _sample_presentation() -> PresentationContent:
    """Create a multi-layout presentation fixture for testing."""
    return PresentationContent(
        presentation_title="Future of Clean Energy",
        subtitle="Strategies for Sustainable Urban Power Grids",
        slides=[
            SlideContent(
                slide_number=2,
                title="Why Clean Energy Matters",
                subtitle="Rapid urbanization requires resilient, low-carbon electricity.",
                layout_type="bullets",
                bullet_points=[
                    "Emission Cuts: Cities generate over two-thirds of energy emissions.",
                    "Grid Resilience: Distributed storage prevents wide-area outages.",
                    "Cost Parity: Solar and wind now compete directly with fossil fuels.",
                ],
                speaker_notes="Open with the strategic urgency for municipal leaders.",
            ),
            SlideContent(
                slide_number=3,
                title="Centralized vs. Distributed Grids",
                subtitle="Comparing legacy infrastructure against modern microgrids.",
                layout_type="two_column",
                left_heading="Legacy Centralized",
                bullet_points=[
                    "Few large power plants",
                    "Long-distance transmission loss",
                ],
                right_heading="Modern Distributed",
                right_points=[
                    "Rooftop solar & local batteries",
                    "Two-way smart metering",
                ],
                speaker_notes="Highlight how microgrids improve outage recovery.",
            ),
            SlideContent(
                slide_number=4,
                title="Illustrative Transition Milestones",
                subtitle="Example planning benchmarks for city energy roadmaps.",
                layout_type="stats",
                stats=[
                    StatItem(value="40%", label="Illustrative 5-year storage target"),
                    StatItem(value="2x", label="Peak demand flexibility gain"),
                    StatItem(value="2030", label="Target smart-meter rollout"),
                ],
                bullet_points=[
                    "Phased Upgrades: Prioritize hospitals and transit hubs first.",
                ],
                speaker_notes="Clarify that numbers are illustrative roadmap examples.",
            ),
            SlideContent(
                slide_number=5,
                title="Core Guiding Principle",
                subtitle="Design systems for reliability before raw capacity.",
                layout_type="quote_highlight",
                highlight_text=(
                    "The cleanest kilowatt-hour is the one you never waste "
                    "through inefficient transmission."
                ),
                bullet_points=[
                    "Efficiency First: Retrofit buildings before expanding supply.",
                ],
                speaker_notes="Pause on this slide to reinforce the main thesis.",
            ),
            SlideContent(
                slide_number=6,
                title="Key Takeaways & Next Steps",
                subtitle="Immediate priorities for leadership teams.",
                layout_type="conclusion",
                bullet_points=[
                    "Audit municipal electricity demand hotspots.",
                    "Pilot battery storage on one critical facility.",
                    "Track progress quarterly with public KPIs.",
                ],
                speaker_notes="Invite questions and discuss pilot ownership.",
            ),
        ],
    )


# ---------------------------------------------------------------------------
# Input validation & helpers
# ---------------------------------------------------------------------------

def test_validate_inputs_accepts_valid_values():
    errors = validate_inputs(
        topic="Artificial Intelligence in Education",
        num_slides=7,
        audience="Students / Beginners",
        style="Modern Corporate",
        additional_notes="Keep language friendly and simple.",
    )
    assert errors == []


@pytest.mark.parametrize(
    "topic",
    ["", "   ", "AI", "!!!???", "A" * 205],
)
def test_validate_inputs_rejects_bad_topics(topic):
    errors = validate_inputs(topic, 5, "Students / Beginners", "Minimalist Clean")
    assert len(errors) >= 1


def test_validate_inputs_checks_slide_bounds():
    assert validate_inputs("Valid Topic", 2, "Investors", "Startup Pitch")
    assert validate_inputs("Valid Topic", 21, "Investors", "Startup Pitch")
    assert validate_inputs("Valid Topic", 3, "Investors", "Startup Pitch") == []
    assert validate_inputs("Valid Topic", 20, "Investors", "Startup Pitch") == []


def test_validate_inputs_rejects_unknown_style_and_blank_audience():
    errors = validate_inputs("Valid Topic", 5, "  ", "Nonexistent Style")
    assert len(errors) == 2


def test_sanitize_filename():
    assert sanitize_filename("AI: The Future? 2026!") == "ai_the_future_2026.pptx"
    assert sanitize_filename("   !!!   ") == "ai_presentation.pptx"


# ---------------------------------------------------------------------------
# Gemini service (mocked — no real API call needed)
# ---------------------------------------------------------------------------

def test_get_api_key_rejects_placeholders(monkeypatch):
    monkeypatch.setattr(gemini_service, "load_dotenv", lambda **kwargs: None)
    monkeypatch.setenv("GEMINI_API_KEY", "your_gemini_api_key_here")
    assert gemini_service.get_api_key() is None
    assert gemini_service.is_api_key_configured() is False

    monkeypatch.setenv("GEMINI_API_KEY", "   ")
    assert gemini_service.get_api_key() is None

    monkeypatch.setenv("GEMINI_API_KEY", "AIzaFakeTestKey123")
    assert gemini_service.is_api_key_configured() is True


def test_generate_raises_when_key_missing(monkeypatch):
    monkeypatch.setattr(gemini_service, "get_api_key", lambda: None)
    with pytest.raises(gemini_service.PresentationGenerationError, match="API key not found"):
        gemini_service.generate_presentation_content(
            topic="Quantum Computing",
            num_slides=5,
            audience="Students / Beginners",
            style="Modern Corporate",
        )


def test_generate_parses_structured_response(monkeypatch):
    sample = _sample_presentation()
    mock_response = SimpleNamespace(parsed=None, text=sample.model_dump_json())

    mock_client = MagicMock()
    mock_client.models.generate_content.return_value = mock_response

    monkeypatch.setattr(gemini_service, "get_api_key", lambda: "test-key-not-real")
    with patch("gemini_service.genai.Client", return_value=mock_client):
        result = gemini_service.generate_presentation_content(
            topic="Future of Clean Energy",
            num_slides=6,
            audience="Executive / Leadership",
            style="Modern Corporate",
        )

    assert result.total_slides() == 6
    assert result.presentation_title == "Future of Clean Energy"
    assert [s.slide_number for s in result.slides] == [2, 3, 4, 5, 6]
    mock_client.models.generate_content.assert_called_once()


def test_redact_secret_never_leaks_key():
    cleaned = gemini_service._redact_secret(
        "Request failed with key super-secret-xyz", "super-secret-xyz"
    )
    assert "super-secret-xyz" not in cleaned
    assert "[REDACTED]" in cleaned


# ---------------------------------------------------------------------------
# PowerPoint builder
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("style", STYLE_OPTIONS)
def test_build_pptx_all_themes(style):
    content = _sample_presentation()
    pptx_bytes = build_pptx_bytes(
        content=content,
        audience="Executive / Leadership",
        style=style,
        include_notes=True,
    )
    assert isinstance(pptx_bytes, bytes)
    assert len(pptx_bytes) > 20_000

    # Re-open with python-pptx and verify slide count, title, and speaker notes
    loaded = Presentation(io.BytesIO(pptx_bytes))
    assert len(loaded.slides) == content.total_slides()

    slide_1_text = "\n".join(
        shape.text for shape in loaded.slides[0].shapes if shape.has_text_frame
    )
    assert "Future of Clean Energy" in slide_1_text

    notes_text = loaded.slides[1].notes_slide.notes_text_frame.text
    assert "strategic urgency" in notes_text


def test_build_pptx_without_notes():
    content = _sample_presentation()
    pptx_bytes = build_pptx_bytes(
        content=content,
        audience="Students / Beginners",
        style="Minimalist Clean",
        include_notes=False,
    )
    loaded = Presentation(io.BytesIO(pptx_bytes))
    assert loaded.slides[1].has_notes_slide is False
