# AI Presentation Generator

A beginner-friendly web application that turns any topic into a polished, themed, downloadable **PowerPoint (`.pptx`)** presentation using **Python**, **Streamlit**, the latest **Google Gemini API (`google-genai`)**, and **python-pptx**.

## Features

- **Structured AI Slide Generation**: Uses `google-genai` structured JSON output with Pydantic schemas so every slide has a clean headline, takeaway subtitle, varied layout, concise bullet points, and speaker notes.
- **6 Built-in Professional Themes**:
  - Modern Corporate
  - Minimalist Clean
  - Creative Bold
  - Academic Research
  - Tech Dark
  - Startup Pitch
- **5 Varied Slide Layouts**: Title slide, single-card bullets, two-column comparisons, metric/KPI cards, editorial quote/highlight callout, and numbered conclusion takeaways.
- **Live Slide Preview & Inline Editing**: Preview styled slides right inside Streamlit, tweak any headline, bullet, or speaker note, and download the updated `.pptx` instantly.
- **Secure API Key Management**: Reads `GEMINI_API_KEY` exclusively from `.env` (excluded from Git via `.gitignore`).
- **Validation & Friendly Error Handling**: Validates topic length, slide bounds, audience, and style, and explains API/network/quota errors clearly without leaking secrets.

## Project Structure

```text
AI Presentation Generator/
├── app.py               # Streamlit user interface (inputs, preview, editor, download)
├── gemini_service.py    # Google Gemini API integration using google-genai SDK
├── ppt_builder.py       # Widescreen (16:9) PowerPoint builder & visual themes
├── models.py            # Pydantic schemas, dropdown options, input validation
├── tests/
│   └── test_app.py      # Automated unit tests (no API key required)
├── requirements.txt     # Python dependencies
├── .env.example         # Safe template showing required environment variables
├── .env                 # Your local API key (ignored by Git — never commit!)
├── .gitignore           # Excludes .env, virtualenvs, cache, and *.pptx files
└── README.md            # Setup, run, and testing instructions
```

## Setup Guide (Step by Step)

### 1. Install Dependencies

Open a terminal inside the project folder and run:

```bash
pip install -r requirements.txt
```

*(Recommended optional step: create and activate a virtual environment first using `python -m venv .venv` and `.venv\Scripts\activate` on Windows.)*

### 2. Add Your Google Gemini API Key

1. Get an API key from [Google AI Studio](https://aistudio.google.com/apikey).
2. Open the `.env` file in this folder (or copy `.env.example` to `.env`).
3. Paste your key next to `GEMINI_API_KEY=`:

```env
GEMINI_API_KEY=your_real_api_key_here
GEMINI_MODEL=gemini-flash-latest
```

> **Security Tip:** Never paste your API key into `.py` files or commit `.env` to Git. The `.gitignore` file already excludes `.env`.

### 3. Run the App

```bash
streamlit run app.py
```

Streamlit will open the app in your browser (usually at `http://localhost:8501`).

### 4. Generate a Presentation

1. Enter a **topic** (or click one of the quick example buttons).
2. Choose **number of slides** (3–20), **target audience**, and **presentation style** in the sidebar.
3. Click **Generate Presentation**.
4. Review the **Slide Preview**, optionally tweak text in **Edit Slides**, and click **Download PowerPoint (.pptx)**.

## Running Automated Tests

Run the test suite without needing an API key (Gemini calls are mocked):

```bash
pytest -v
```

This verifies:
- Input validation rules & filename sanitization
- Placeholder API key rejection & secret redaction
- Structured JSON parsing from Gemini responses
- Real `.pptx` generation across all 6 visual themes and all slide layouts
- Speaker notes toggling

## Troubleshooting

- **"API Key Missing (.env)"**: Make sure `.env` is saved in the project root folder and `GEMINI_API_KEY=` has your actual key with no extra quotes or spaces.
- **"Model not found"**: Set `GEMINI_MODEL` in `.env` (or pick another model under **Advanced Options** in the sidebar) to a model enabled for your API key.
- **Rate limit / quota error**: Wait a minute and try again, or switch to a lighter Flash model.
## Project Objective

The main objective of this project is to develop an AI-based Presentation Generator using the Google Gemini API.

It automatically generates slide-wise presentation content based on the user's topic, target audience, number of slides, and presentation style.

## Key Features

- AI-powered content generation
- Customizable number of slides
- Target audience selection
- Multiple presentation styles
- Automatic PowerPoint generation
- Downloadable PPTX file

## Technologies Used

- Python
- Streamlit
- Google Gemini API
- Python-pptx
- Pydantic