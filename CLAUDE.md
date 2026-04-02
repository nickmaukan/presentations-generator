# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Overview

This is a Python-based automated presentation generator using `python-pptx`. It creates professional PowerPoint decks for business topics: AI Company system architecture, 5 income agencies, Lumivero software, Trading Bot, and 2026 Action Plan.

## Commands

```bash
# Generate all presentations
python create_presentations.py

# Generate 3 versions (informal/casual/formal) of all presentations
python create_3_versions.py

# Install dependencies
pip install python-pptx
```

## Architecture

**Core generators:**
- `create_presentations.py` — Main generator, creates 5 PPTX files with consistent corporate style (dark blue palette)
- `create_3_versions.py` — Generates all 5 presentations in 3 styles each: informal (vibrant/coral), casual (modern blue/green), formal (navy/corporate)

**Slide utilities** (shared across generators):
- `add_title_slide()` — Title + subtitle on blank layout
- `add_section_slide()` — Full-width colored banner with centered title
- `add_content_slide()` — Title + bullet list
- `add_two_column_slide()` — Split content layout
- `add_table_slide()` — Table with styled headers

**Color palettes:**
- Corporate: `DARK_BLUE` (0,51,102), `ACCENT_BLUE` (0,112,192), `LIGHT_GRAY`, `WHITE`, `BLACK`
- Each style variant in `create_3_versions.py` defines its own palette

**Output path:** All files save to `/Users/nickmaukan/.openclaw/workspace/presentations/01-05_*.pptx`

## Key Patterns

- Uses `prs.slide_layouts[6]` (blank layout) for full control
- Slide dimensions: 10" × 7.5" (main), 13.333" × 7.5" (widescreen in 3-versions)
- Font sizes: 44pt titles, 32pt slide titles, 18pt body, 12pt table text
- Tables use `table.cell(row, col).text = data` pattern
- Text boxes use `text_frame.paragraphs[0]` for single-paragraph content

## Analysis Notes

`ANALISIS_REVISOR.md` contains a quality review identifying 5 empty slides (titles without content) across the decks and suggests fixes. This is useful context if editing presentation content.
