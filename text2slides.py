#!/usr/bin/env python3
"""
text2slides — Convert raw text into professional PowerPoint slides.
Uses open-source LLM (Llama via Groq free API) to structure content,
then generates a polished .pptx via python-pptx.

Usage:
  python3 text2slides.py
"""

import os
import sys
import json
import textwrap

# ─────────────────────────────────────────────
# LLM BACKEND  (open-source Llama via Groq)
# ─────────────────────────────────────────────
try:
    from groq import Groq
    GROQ_AVAILABLE = True
except ImportError:
    GROQ_AVAILABLE = False


SYSTEM_PROMPT = """You are a professional presentation designer.
Given raw text, extract 5–6 concise slides for a PowerPoint deck.

Return ONLY a JSON object — no markdown fences, no extra text — with this exact shape:
{
  "title": "Overall presentation title",
  "subtitle": "One-line subtitle or date/author",
  "theme": "brief topic keyword (e.g. technology, finance, healthcare, education)",
  "slides": [
    {
      "title": "Slide title (max 8 words)",
      "layout": "bullets | two-column | stat-callout | timeline",
      "content": {
        // For bullets:
        "points": ["Point 1", "Point 2", "Point 3"]   // 3-5 items, ≤15 words each

        // For two-column:
        "left_header": "Left heading",
        "left_points": ["...", "..."],
        "right_header": "Right heading",
        "right_points": ["...", "..."]

        // For stat-callout (key numbers/facts):
        "stats": [
          {"value": "42%", "label": "Growth rate"},
          {"value": "3x", "label": "Faster"},
          {"value": "$2M", "label": "Saved"}
        ]

        // For timeline (process/steps):
        "steps": [
          {"number": "01", "title": "Step name", "desc": "Short description"},
          {"number": "02", "title": "Step name", "desc": "Short description"}
        ]
      },
      "speaker_note": "Brief presenter note (1-2 sentences)"
    }
  ]
}

Rules:
- First slide must be a title/intro slide (use layout: "bullets" with 3 key takeaways).
- Last slide should be a summary/conclusion or call-to-action.
- Be concise: slides are for scanning, not reading.
- Choose layout based on content type (data → stat-callout, process → timeline, comparison → two-column, general → bullets).
"""


def call_llm_groq(raw_text: str, api_key: str) -> dict:
    client = Groq(api_key=api_key)
    response = client.chat.completions.create(
        model="llama-3.3-70b-versatile",
        messages=[
            {"role": "system", "content": SYSTEM_PROMPT},
            {"role": "user", "content": f"Convert this text into presentation slides:\n\n{raw_text}"}
        ],
        temperature=0.4,
        max_tokens=2000,
    )
    text = response.choices[0].message.content.strip()
    # Strip markdown fences if model added them
    if text.startswith("```"):
        text = text.split("```")[1]
        if text.startswith("json"):
            text = text[4:]
    return json.loads(text)


def call_llm_ollama(raw_text: str, model: str = "llama3") -> dict:
    """Fallback: local Ollama instance."""
    import urllib.request
    payload = json.dumps({
        "model": model,
        "prompt": SYSTEM_PROMPT + f"\n\nConvert this text into presentation slides:\n\n{raw_text}",
        "stream": False,
        "format": "json"
    }).encode()
    req = urllib.request.Request(
        "http://localhost:11434/api/generate",
        data=payload,
        headers={"Content-Type": "application/json"}
    )
    with urllib.request.urlopen(req, timeout=120) as resp:
        result = json.loads(resp.read())
    return json.loads(result["response"])


def call_llm_rule_based(raw_text: str) -> dict:
    """
    Pure rule-based fallback (no API needed).
    Splits text into paragraphs and distributes into 5 slides.
    """
    import re
    lines = [l.strip() for l in raw_text.strip().splitlines() if l.strip()]
    
    # Try to detect a title from the first line
    title = lines[0] if lines else "Presentation"
    body_lines = lines[1:] if len(lines) > 1 else lines

    # Chunk into 4 content groups
    chunk_size = max(1, len(body_lines) // 4)
    chunks = []
    for i in range(0, len(body_lines), chunk_size):
        chunk = body_lines[i:i+chunk_size]
        if chunk:
            chunks.append(chunk)

    while len(chunks) < 4:
        chunks.append(["(No additional content)"])

    def truncate(text, words=15):
        ws = text.split()
        return " ".join(ws[:words]) + ("…" if len(ws) > words else "")

    slides = [
        {
            "title": "Overview",
            "layout": "bullets",
            "content": {"points": [truncate(l) for l in chunks[0][:4]]},
            "speaker_note": "Introduce the main topic."
        },
        {
            "title": "Key Points",
            "layout": "bullets",
            "content": {"points": [truncate(l) for l in chunks[1][:4]]},
            "speaker_note": "Cover the primary details."
        },
        {
            "title": "Details",
            "layout": "bullets",
            "content": {"points": [truncate(l) for l in chunks[2][:4]]},
            "speaker_note": "Elaborate on supporting information."
        },
        {
            "title": "Analysis",
            "layout": "bullets",
            "content": {"points": [truncate(l) for l in chunks[3][:4]]},
            "speaker_note": "Discuss implications."
        },
        {
            "title": "Summary & Next Steps",
            "layout": "bullets",
            "content": {"points": [
                "Key insight from the content above",
                "Recommended actions",
                "Questions & discussion"
            ]},
            "speaker_note": "Close the presentation."
        },
    ]

    return {
        "title": title,
        "subtitle": "Generated Presentation",
        "theme": "general",
        "slides": slides
    }


def structure_content(raw_text: str) -> dict:
    """Try LLM backends in order: Groq → Ollama → Rule-based."""
    
    # 1. Try Groq (open-source Llama model, free tier)
    api_key = os.environ.get("GROQ_API_KEY", "")
    if api_key and GROQ_AVAILABLE:
        print("  → Using Llama 3.3 (Groq)…")
        try:
            return call_llm_groq(raw_text, api_key)
        except Exception as e:
            print(f"  ⚠ Groq failed: {e}. Trying next backend…")

    # 2. Try local Ollama
    try:
        import urllib.request
        urllib.request.urlopen("http://localhost:11434", timeout=2)
        print("  → Using local Ollama (llama3)…")
        return call_llm_ollama(raw_text)
    except Exception:
        pass

    # 3. Rule-based fallback
    print("  → No LLM available — using rule-based parser.")
    print("     Tip: Set GROQ_API_KEY env var for AI-powered slide generation.")
    print("     Get a free key at https://console.groq.com\n")
    return call_llm_rule_based(raw_text)


# ─────────────────────────────────────────────
# PPTX GENERATOR  (pure Python via python-pptx)
# ─────────────────────────────────────────────

try:
    from pptx import Presentation
    from pptx.util import Inches, Pt, Emu
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
    from pptx.enum.shapes import MSO_SHAPE
    PPTX_AVAILABLE = True
except ImportError:
    PPTX_AVAILABLE = False


# ── Palette selection based on theme ──────────────────────────────────────
PALETTES = {
    "technology":  {"bg": "1E2761", "accent": "4FC3F7", "text": "FFFFFF", "card": "243380", "muted": "90CAF9"},
    "finance":     {"bg": "1B3A2D", "accent": "4CAF7D", "text": "FFFFFF", "card": "214536", "muted": "A5D6B5"},
    "healthcare":  {"bg": "1A3C5E", "accent": "29B6F6", "text": "FFFFFF", "card": "1E4A72", "muted": "90CAF9"},
    "education":   {"bg": "2D1B5E", "accent": "AB47BC", "text": "FFFFFF", "card": "3A2375", "muted": "CE93D8"},
    "marketing":   {"bg": "7B1F3A", "accent": "F48FB1", "text": "FFFFFF", "card": "8F2445", "muted": "F8BBD0"},
    "general":     {"bg": "21295C", "accent": "02C39A", "text": "FFFFFF", "card": "28347A", "muted": "80DEEA"},
}

LIGHT = {
    "bg": "F8F9FC",
    "card": "FFFFFF",
    "cardBorder": "E2E8F0",
    "text": "1A202C",
    "muted": "64748B",
}

SLIDE_W = Inches(10)
SLIDE_H = Inches(5.625)


def _hex(color_str: str) -> RGBColor:
    """Convert a 6-char hex string to RGBColor."""
    return RGBColor.from_string(color_str)


def _add_shape(slide, shape_type, left, top, width, height, fill_hex=None, line_hex=None, line_width=None):
    """Helper to add a shape with fill/line colors."""
    shape = slide.shapes.add_shape(shape_type, left, top, width, height)
    if fill_hex:
        shape.fill.solid()
        shape.fill.fore_color.rgb = _hex(fill_hex)
    else:
        shape.fill.background()
    if line_hex:
        shape.line.color.rgb = _hex(line_hex)
        if line_width:
            shape.line.width = Pt(line_width)
    else:
        shape.line.fill.background()
    return shape


def _add_textbox(slide, left, top, width, height, text, font_size=14,
                 bold=False, color_hex="000000", font_name="Calibri",
                 align="left", valign="middle"):
    """Helper to add a text box with styling."""
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    # Set vertical alignment
    if valign == "middle":
        try:
            bodyPr = tf._txBody.bodyPr
            bodyPr.set('anchor', 'ctr')
        except Exception:
            pass
    elif valign == "top":
        try:
            bodyPr = tf._txBody.bodyPr
            bodyPr.set('anchor', 't')
        except Exception:
            pass

    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.bold = bold
    p.font.color.rgb = _hex(color_hex)
    p.font.name = font_name

    if align == "left":
        p.alignment = PP_ALIGN.LEFT
    elif align == "center":
        p.alignment = PP_ALIGN.CENTER
    elif align == "right":
        p.alignment = PP_ALIGN.RIGHT

    # Remove default margins
    tf.margin_top = Emu(0)
    tf.margin_bottom = Emu(0)
    tf.margin_left = Emu(45720)  # ~0.05 inch
    tf.margin_right = Emu(45720)

    return txBox


def _set_slide_bg(slide, color_hex):
    """Set the background color of a slide."""
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = _hex(color_hex)


def generate_pptx(structured: dict, output_path: str) -> str:
    """Generate a polished PPTX using python-pptx."""
    if not PPTX_AVAILABLE:
        raise RuntimeError(
            "python-pptx is not installed. Run: pip install python-pptx"
        )

    theme_key = (structured.get("theme") or "general").lower()
    P = PALETTES.get(theme_key, PALETTES["general"])
    L = dict(LIGHT)  # copy
    L["accent"] = P["accent"]
    L["accentDark"] = P["bg"]

    pres = Presentation()
    pres.slide_width = SLIDE_W
    pres.slide_height = SLIDE_H

    # Use a blank layout
    blank_layout = pres.slide_layouts[6]  # Blank layout

    # ─────────────────────────────────────────────
    # Slide 0 — TITLE SLIDE (dark)
    # ─────────────────────────────────────────────
    sl = pres.slides.add_slide(blank_layout)
    _set_slide_bg(sl, P["bg"])

    # Decorative circles (top-right)
    _add_shape(sl, MSO_SHAPE.OVAL,
               Inches(7.8), Inches(-1.2), Inches(3.5), Inches(3.5),
               fill_hex=P["accent"], line_hex=P["accent"])
    _add_shape(sl, MSO_SHAPE.OVAL,
               Inches(8.5), Inches(-0.6), Inches(2.0), Inches(2.0),
               fill_hex=P["accent"], line_hex=P["accent"])

    # Bottom accent bar
    _add_shape(sl, MSO_SHAPE.RECTANGLE,
               Inches(0), Inches(5.1), Inches(10), Inches(0.525),
               fill_hex=P["accent"], line_hex=P["accent"])

    # Title text
    _add_textbox(sl, Inches(0.6), Inches(1.4), Inches(8.5), Inches(1.5),
                 structured.get("title", "Presentation"),
                 font_size=40, bold=True, color_hex=P["text"],
                 font_name="Cambria", align="left", valign="middle")

    # Divider line
    _add_shape(sl, MSO_SHAPE.RECTANGLE,
               Inches(0.6), Inches(2.9), Inches(1.4), Inches(0.05),
               fill_hex=P["accent"], line_hex=P["accent"])

    # Subtitle
    _add_textbox(sl, Inches(0.6), Inches(3.0), Inches(7), Inches(0.7),
                 structured.get("subtitle", ""),
                 font_size=16, color_hex=P["muted"],
                 font_name="Calibri", align="left", valign="middle")

    # ─────────────────────────────────────────────
    # Content slides
    # ─────────────────────────────────────────────
    for slide_data in structured.get("slides", []):
        layout = (slide_data.get("layout") or "bullets").lower()
        if layout == "two-column":
            _add_two_column_slide(pres, blank_layout, slide_data, P, L)
        elif layout == "stat-callout":
            _add_stat_slide(pres, blank_layout, slide_data, P, L)
        elif layout == "timeline":
            _add_timeline_slide(pres, blank_layout, slide_data, P, L)
        else:
            _add_bullets_slide(pres, blank_layout, slide_data, P, L)

    pres.save(output_path)
    return output_path


def _add_slide_header(slide, title, accent_dark_hex):
    """Add the colored header bar + title text used on content slides."""
    _add_shape(slide, MSO_SHAPE.RECTANGLE,
               Inches(0), Inches(0), Inches(10), Inches(1.05),
               fill_hex=accent_dark_hex, line_hex=accent_dark_hex)
    _add_textbox(slide, Inches(0.5), Inches(0.05), Inches(9), Inches(0.95),
                 title, font_size=26, bold=True, color_hex="FFFFFF",
                 font_name="Cambria", align="left", valign="middle")


# ── BULLETS ────────────────────────────────────────────────────────────────
def _add_bullets_slide(pres, layout, slide_data, P, L):
    sl = pres.slides.add_slide(layout)
    _set_slide_bg(sl, L["bg"])
    _add_slide_header(sl, slide_data.get("title", ""), L["accentDark"])

    points = (slide_data.get("content", {}).get("points") or [])[:5]
    card_h = 0.72
    card_gap = 0.12
    start_y = 1.25

    for i, pt in enumerate(points):
        y = start_y + i * (card_h + card_gap)

        # Card background
        _add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE,
                   Inches(0.5), Inches(y), Inches(9), Inches(card_h),
                   fill_hex=L["card"], line_hex=L["cardBorder"], line_width=0.5)

        # Accent dot
        _add_shape(sl, MSO_SHAPE.OVAL,
                   Inches(0.75), Inches(y + 0.27), Inches(0.18), Inches(0.18),
                   fill_hex=L["accent"], line_hex=L["accent"])

        # Text
        _add_textbox(sl, Inches(1.1), Inches(y + 0.05), Inches(8.1), Inches(card_h - 0.1),
                     pt, font_size=14, color_hex=L["text"],
                     font_name="Calibri", align="left", valign="middle")

    # Speaker note
    note = slide_data.get("speaker_note", "")
    if note:
        sl.notes_slide.notes_text_frame.text = note


# ── TWO-COLUMN ─────────────────────────────────────────────────────────────
def _add_two_column_slide(pres, layout, slide_data, P, L):
    sl = pres.slides.add_slide(layout)
    _set_slide_bg(sl, L["bg"])
    _add_slide_header(sl, slide_data.get("title", ""), L["accentDark"])

    c = slide_data.get("content", {})
    cols = [
        {"header": c.get("left_header", "Left"), "points": c.get("left_points", []), "x": 0.4},
        {"header": c.get("right_header", "Right"), "points": c.get("right_points", []), "x": 5.3},
    ]

    for col in cols:
        # Column header
        _add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE,
                   Inches(col["x"]), Inches(1.2), Inches(4.3), Inches(0.55),
                   fill_hex=L["accent"], line_hex=L["accent"])
        _add_textbox(sl, Inches(col["x"] + 0.1), Inches(1.2), Inches(4.1), Inches(0.55),
                     col["header"], font_size=15, bold=True, color_hex="FFFFFF",
                     font_name="Cambria", align="center", valign="middle")

        # Points
        for i, pt in enumerate((col["points"] or [])[:4]):
            y = 1.9 + i * 0.78
            _add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE,
                       Inches(col["x"]), Inches(y), Inches(4.3), Inches(0.68),
                       fill_hex=L["card"], line_hex=L["cardBorder"], line_width=0.5)
            _add_shape(sl, MSO_SHAPE.OVAL,
                       Inches(col["x"] + 0.18), Inches(y + 0.24), Inches(0.16), Inches(0.16),
                       fill_hex=L["accent"], line_hex=L["accent"])
            _add_textbox(sl, Inches(col["x"] + 0.45), Inches(y + 0.04), Inches(3.75), Inches(0.62),
                         pt, font_size=13, color_hex=L["text"],
                         font_name="Calibri", align="left", valign="middle")

    note = slide_data.get("speaker_note", "")
    if note:
        sl.notes_slide.notes_text_frame.text = note


# ── STAT-CALLOUT ───────────────────────────────────────────────────────────
def _add_stat_slide(pres, layout, slide_data, P, L):
    sl = pres.slides.add_slide(layout)
    _set_slide_bg(sl, P["bg"])

    _add_textbox(sl, Inches(0.5), Inches(0.3), Inches(9), Inches(0.9),
                 slide_data.get("title", ""), font_size=30, bold=True,
                 color_hex=P["text"], font_name="Cambria", align="center", valign="middle")

    # Thin divider
    _add_shape(sl, MSO_SHAPE.RECTANGLE,
               Inches(3.5), Inches(1.25), Inches(3), Inches(0.04),
               fill_hex=P["accent"], line_hex=P["accent"])

    stats = (slide_data.get("content", {}).get("stats") or [])[:3]
    total_w = len(stats) * 2.6 + (len(stats) - 1) * 0.4
    start_x = (10 - total_w) / 2

    for i, stat in enumerate(stats):
        x = start_x + i * 3.0
        y = 1.6

        _add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE,
                   Inches(x), Inches(y), Inches(2.6), Inches(2.7),
                   fill_hex=P["card"], line_hex=P["accent"], line_width=1.5)
        _add_textbox(sl, Inches(x + 0.1), Inches(y + 0.35), Inches(2.4), Inches(1.1),
                     stat.get("value", ""), font_size=48, bold=True,
                     color_hex=P["accent"], font_name="Cambria", align="center", valign="middle")
        _add_textbox(sl, Inches(x + 0.1), Inches(y + 1.6), Inches(2.4), Inches(0.9),
                     stat.get("label", ""), font_size=13,
                     color_hex=P["muted"], font_name="Calibri", align="center", valign="top")

    note = slide_data.get("speaker_note", "")
    if note:
        sl.notes_slide.notes_text_frame.text = note


# ── TIMELINE ───────────────────────────────────────────────────────────────
def _add_timeline_slide(pres, layout, slide_data, P, L):
    sl = pres.slides.add_slide(layout)
    _set_slide_bg(sl, L["bg"])
    _add_slide_header(sl, slide_data.get("title", ""), L["accentDark"])

    steps = (slide_data.get("content", {}).get("steps") or [])[:4]
    card_w = 1.9
    gap = 0.2
    total_w = len(steps) * card_w + (len(steps) - 1) * gap
    start_x = (10 - total_w) / 2

    # Connector line
    if len(steps) > 1:
        _add_shape(sl, MSO_SHAPE.RECTANGLE,
                   Inches(start_x + 0.95), Inches(2.55),
                   Inches(total_w - 0.9), Inches(0.06),
                   fill_hex=L["accent"], line_hex=L["accent"])

    for i, step in enumerate(steps):
        x = start_x + i * (card_w + gap)

        # Card
        _add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE,
                   Inches(x), Inches(1.25), Inches(card_w), Inches(3.7),
                   fill_hex=L["card"], line_hex=L["cardBorder"], line_width=0.5)

        # Number circle
        _add_shape(sl, MSO_SHAPE.OVAL,
                   Inches(x + 0.7), Inches(2.25), Inches(0.55), Inches(0.55),
                   fill_hex=L["accent"], line_hex=L["accent"])
        _add_textbox(sl, Inches(x + 0.7), Inches(2.25), Inches(0.55), Inches(0.55),
                     step.get("number", str(i + 1)), font_size=14, bold=True,
                     color_hex="FFFFFF", font_name="Cambria", align="center", valign="middle")

        # Step title
        _add_textbox(sl, Inches(x + 0.1), Inches(1.35), Inches(card_w - 0.2), Inches(0.8),
                     step.get("title", ""), font_size=13, bold=True,
                     color_hex=L["accentDark"], font_name="Cambria", align="center", valign="middle")

        # Description
        _add_textbox(sl, Inches(x + 0.12), Inches(3.0), Inches(card_w - 0.24), Inches(1.8),
                     step.get("desc", ""), font_size=11,
                     color_hex=L["muted"], font_name="Calibri", align="center", valign="top")

    note = slide_data.get("speaker_note", "")
    if note:
        sl.notes_slide.notes_text_frame.text = note


# ─────────────────────────────────────────────
# CONSOLE UI
# ─────────────────────────────────────────────

BANNER = r"""
╔══════════════════════════════════════════════╗
║       TEXT → SLIDES  (open-source AI)        ║
║   Convert raw text into professional PPTX    ║
╚══════════════════════════════════════════════╝
"""

def get_raw_text() -> str:
    print("\n📝 Paste or type your text below.")
    print("   When done, type END on a new line and press Enter:\n")
    lines = []
    while True:
        try:
            line = input()
        except EOFError:
            break
        if line.strip().upper() == "END":
            break
        lines.append(line)
    return "\n".join(lines).strip()


def main():
    print(BANNER)

    # 1. Get raw text
    raw_text = get_raw_text()
    if not raw_text:
        print("❌ No text provided. Exiting.")
        sys.exit(1)

    # 2. Output path — always save in the same folder as this script
    script_dir = os.path.dirname(os.path.abspath(__file__))
    output_path = os.path.join(script_dir, "presentation.pptx")

    # 3. Structure content via LLM
    print("\n🤖 Structuring content…")
    try:
        structured = structure_content(raw_text)
    except json.JSONDecodeError as e:
        print(f"❌ LLM returned invalid JSON: {e}")
        print("   Falling back to rule-based parser…")
        structured = call_llm_rule_based(raw_text)
    except Exception as e:
        print(f"❌ Error: {e}")
        sys.exit(1)

    slide_count = len(structured.get("slides", []))
    print(f"  ✓ {slide_count} slides planned: {structured.get('title', '')}")

    # 4. Generate PPTX
    print("\n🎨 Generating presentation…")
    try:
        generate_pptx(structured, output_path)
    except Exception as e:
        print(f"❌ PPTX generation failed: {e}")
        sys.exit(1)

    print(f"\n✅ Done!  Saved to: {output_path}")
    print("   Open the file in PowerPoint, LibreOffice Impress, or Google Slides.\n")


if __name__ == "__main__":
    main()
