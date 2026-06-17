# text2slides

Convert raw text into professional PowerPoint slides — from your terminal.

```
╔══════════════════════════════════════════════╗
║       TEXT → SLIDES  (open-source AI)        ║
║   Convert raw text into professional PPTX    ║
╚══════════════════════════════════════════════╝
```

## Quick Start

### Linux / macOS

```bash
# 1. Install dependencies (one-time)
pip install -r requirements.txt

# 2. (Optional) Set a free Groq API key for Llama 3 AI structuring
export GROQ_API_KEY="gsk_..."   # get free key at https://console.groq.com

# 3. Run
python3 text2slides.py
```

### Windows (PowerShell)

```powershell
# 1. Install dependencies (one-time)
pip install -r requirements.txt

# 2. (Optional) Set a free Groq API key for Llama 3 AI structuring
$env:GROQ_API_KEY = "gsk_..."   # get free key at https://console.groq.com

# 3. Run
python text2slides.py
```

### Windows (CMD)

```cmd
REM 1. Install dependencies (one-time)
pip install -r requirements.txt

REM 2. (Optional) Set a free Groq API key for Llama 3 AI structuring
set GROQ_API_KEY=gsk_...

REM 3. Run
python text2slides.py
```

The app will:
1. Ask you to paste / type your text
2. Use AI (or a built-in rule-based parser) to structure 5–6 slides
3. Generate a polished `presentation.pptx` in the project folder

## AI Backends (open-source models, in order)

| Backend | Model | How to enable |
|---------|-------|---------------|
| **Groq** (recommended) | Llama 3.3 70B (free) | `export GROQ_API_KEY=...` |
| **Ollama** (local) | llama3 | Run `ollama serve` with llama3 pulled |
| **Rule-based** (always works) | — built-in — | No setup needed |

## Slide Layouts

The AI picks the best layout for each content type:

| Layout | Used for |
|--------|----------|
| `bullets` | General content, lists |
| `two-column` | Comparisons, pros/cons |
| `stat-callout` | Key numbers, metrics |
| `timeline` | Processes, steps |

## Requirements

- Python 3.8+
- `python-pptx` (generates the `.pptx` file — installed via `requirements.txt`)
- `groq` Python package (optional — for AI-powered structuring)

## Example

```
📝 Paste or type your text below.
   When done, type END on a new line and press Enter:

Our Q3 results exceeded projections. Revenue grew 42% YoY to $12.4M.
Customer acquisition cost dropped by 18% while LTV increased 31%.
We launched 3 new product features with 94% adoption among power users.
Next quarter focus: APAC expansion and enterprise tier rollout.
END

🤖 Structuring content…
  → Using Llama 3.3 (Groq)…
  ✓ 5 slides planned: Q3 Performance Review

🎨 Generating presentation…

✅ Done!  Saved to: c:\Users\you\Desktop\ppt generator\presentation.pptx
```

## Theme Detection

The app auto-selects a color palette based on your topic:

| Topic keyword | Palette |
|---------------|---------|
| technology | Navy & cyan |
| finance | Forest green |
| healthcare | Deep blue |
| education | Purple |
| marketing | Berry |
| (other) | Midnight blue & teal |
