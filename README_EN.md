<div align="center">

# 🎓 Academic-PPT-Craft (`v4`)

**Zero Gray-Box, Defense-Grade Native OOXML PowerPoint Engine & AI Agent Skill for Academic Talks, Thesis Defenses, and Grant Proposals**

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](./LICENSE)
[![Python 3.9+](https://img.shields.io/badge/Python-3.9%2B-3776AB.svg)](https://www.python.org/)
[![OOXML Native](https://img.shields.io/badge/OOXML-100%25%20Native%20Editable-02549D.svg)](./examples/20_recipe_cards_v4.pptx)
[![Agent Skill](https://img.shields.io/badge/Agent%20Skill-Claude%20Code%20%7C%20Cursor%20%7C%20Codex%20%7C%20Antigravity%20%7C%20ChatGPT-C00000.svg)](./SKILL.md)

**[简体中文](./README.md) · [English](./README_EN.md) · [Download 20-Slide Native Editable Showcase (.pptx)](./examples/20_recipe_cards_v4.pptx)**

</div>

---

## Why Academic-PPT-Craft?

Generic LLM slide generators and web AI PPT tools consistently fail in serious academic settings (PhD defenses, conference orals, NSF/NSFC/ERC grant reviews):
- **Frontend "AI Cliché" Visuals**: Pastel gray cards-inside-cards (`#F1F5F9`), emoji badges, CSS left-border stripes, and unreadable `11pt` walls of text.
- **Broken Research Logic**: Confusing an *application scenario* or *hardware prototype* with a *fundamental scientific question*, repeating already-published papers inside future research timelines, and stuffing slides with corporate buzzwords.
- **Distorted or Hallucinated Figures**: Stretching real microscopy/oscilloscope plots out of proportion or replacing authentic experimental evidence with cartoonish AI diagrams.
- **Sloppy Typography**: Orphan 1–2 word line-wraps (`>93%`, `('24)`) dangling on a second line and titles colliding with university logos.

**Academic-PPT-Craft** solves this deterministically by combining an **8-Category × 20-Recipe-Card Academic Logic System** with a **zero-PPT-dependency native OOXML layout & `lint()` verification engine**.

![Before vs After](./assets/before_vs_after.png)

---

## 8 Categories × 20 Standard Academic Recipe Cards

Every recipe card passes `SlideDeck.lint()` (**0 out-of-bounds · 0 collisions · 0 orphan line-wraps · 0.00% aspect-ratio distortion**) and strict OOXML package validation. Every text box, rounded frame, three-line academic table, and causal block connector is **100% natively editable** in PowerPoint and Keynote:

![20 Recipe Cards Overview](./assets/20_recipe_cards_overview.png)

---

## 1-Line Installation

### Claude Code / Cursor / Codex / Antigravity

Clone directly into your AI coding agent's `skills/` directory:

```bash
# Claude Code
git clone https://github.com/bodillabrec-design/academic-ppt-craft.git ~/.claude/skills/academic-ppt-craft

# Cursor
git clone https://github.com/bodillabrec-design/academic-ppt-craft.git .cursor/skills/academic-ppt-craft

# OpenAI Codex CLI
git clone https://github.com/bodillabrec-design/academic-ppt-craft.git ~/.codex/skills/academic-ppt-craft

# Antigravity / Gemini CLI
git clone https://github.com/bodillabrec-design/academic-ppt-craft.git ~/.gemini/config/skills/academic-ppt-craft
```

Install lightweight Python imaging utilities (the core `.pptx` generator itself requires **only Python stdlib + Pillow**—no `python-pptx` needed):

```bash
pip install -r requirements.txt
```

### ChatGPT Web (Code Interpreter)

Zip this repository and upload it alongside your **paper PDF(s)** (plus an optional university template `.pptx`) into ChatGPT, then prompt:

> I uploaded the `academic-ppt-craft` skill archive and my paper PDF. Unzip the skill, read `SKILL.md`, all guides under `references/`, and `demos/build_20_recipe_cards.py`. Do NOT use `python-pptx`; import `scripts/slide_primitives.py` and ensure `deck.lint()` reports `0 errors, 0 warnings`. Follow the 5-stage protocol: output the **Stage 1 Slide-by-Slide Recipe Card Storyboard** first and pause for my confirmation.

---

## Quick Demo

Build and validate all 20 showcase recipe cards locally in 3 seconds (synthetic 300-DPI scientific figures are generated automatically):

```bash
python3 demos/build_20_recipe_cards.py --out-pptx examples/20_recipe_cards_v4.pptx
python3 scripts/validate_pptx.py examples/20_recipe_cards_v4.pptx
```

Switch to the university crimson palette (`themes/crimson_red.json`):

```bash
python3 demos/build_20_recipe_cards.py \
  --theme themes/crimson_red.json \
  --out-pptx examples/20_recipe_cards_crimson.pptx
```

---

## Highlights of the Engine

- **Three-Tier Scientific Question Calibration**: Enforces strict separation between *Application Scenarios (`BG`)*, *Engineering/Algorithmic Carriers (`METH`)*, and *Fundamental Scientific Questions (`RQ`)*.
- **Authentic Paper Figure Extraction (`scripts/extract_paper_assets.py`)**: Extracts embedded figures or crops vector sub-panels at **360 DPI**, purifies near-white scan backgrounds to `#FFFFFF`, strips stray top-left sub-panel glyphs (`a.`, `b.`), and locks native aspect ratios (`fill_ratio >= 70%`).
- **Programmatic Geometry Linter (`SlideDeck.lint()`)**: Computes bounding boxes for every leaf shape to catch text overflow, element collisions, logo overlaps, and single-word orphan wraps before rendering.
- **Synchronized Speaker Script**: Automatically embeds per-slide `Speaker Notes` inside the `.pptx` and exports a standalone slide-indexed Markdown talk script.

---

## License

Released under the [MIT License](./LICENSE). If **Academic-PPT-Craft** saves you hours of formatting before your next defense, conference talk, or grant review, please give it a **Star ⭐**!
