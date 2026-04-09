# Slides Generator

Generate on-brand corporate presentations from YAML briefs using the Massive Rocket brand system.

## Quick Start

```bash
# Set up environment
python3 -m venv .venv
source .venv/bin/activate
pip install python-pptx pyyaml Pillow
brew install d2  # for architecture diagrams

# Load GWS CLI credentials (for Google Slides/Drive)
source .env

# Generate a deck from a YAML brief
python scripts/generate.py briefs/cdp-migration.yaml

# With custom output path
python scripts/generate.py briefs/cdp-migration.yaml -o output/custom_name.pptx
```

## Project Structure

```
engine/                  # Reusable presentation engine (Python package)
  __init__.py
  brand.py               # Loads brand/config.json into BrandConfig
  helpers.py             # Low-level pptx shape primitives
  layouts.py             # Slide layout builders (11 types)
  builder.py             # YAML brief parser + layout dispatch

briefs/                  # YAML brief files (one per deck)
  cdp-migration.yaml     # CDP Migration Sales Deck

brand/                   # Brand assets and config
  config.json            # Colors, fonts, logo, slide dimensions
  guidelines.md          # Brand guidelines reference (tone, typography, color rules)
  d2-theme.d2            # Brand color reference for D2 diagrams
  logo.png               # Company logo (add your own)

references/              # Project case studies for proof points (binary — gitignored)
  index.yaml             # Reference index with proof points, phases, tools (tracked)
  justeat/               # Just Eat — Project Data Ignite
  elf/                   # e.l.f. Cosmetics — IDR, Golden Record, Hightouch
  rtl/                   # RTL+ — Strategy Paper

diagrams/                # D2 source files and rendered PNGs
  cdp-data-flow.d2       # End-to-end CDP architecture
  idr-golden-record.d2   # Identity resolution deep-dive

templates/               # Source PPTX templates (binary — gitignored)

scripts/
  generate.py            # CLI: generate a deck from a YAML brief
  build_cdp_deck.py      # Legacy wrapper for CDP deck
  extract-template.sh    # Pull a Google Slides deck → JSON template
  create-deck.sh         # Create a new Google Slides deck
  preview.sh             # Open a deck in Chrome

output/                  # Generated PPTX files (gitignored)

.env                     # GWS CLI OAuth credentials (gitignored — never commit)
.mcp.json                # Chrome DevTools MCP server config
```

## Design Principles

- **Outfit font family** throughout — Outfit Bold for titles, Outfit Light for body
- **Light/white backgrounds** for all slides — no dark full-bleed slides
- **No decorative emojis or icons** — use typography, color blocks, numbered indicators, red accent bars
- **Proof over promise** — back claims with client results from `references/index.yaml`
- **One idea per slide** — if you're cramming, add another slide
- See `brand/guidelines.md` for complete brand rules

## Creating a New Deck

### 1. Write a brief

Create a YAML file in `briefs/`. The brief defines every slide:

```yaml
meta:
  title: "My Deck"
  output_filename: "My_Deck.pptx"

slides:
  - type: title
    title: "Main Title"
    subtitle: "Supporting line"

  - type: section_divider
    title: "Section Name"
    subtitle: "Section description"

  - type: three_column
    title: "Slide Title"
    handwriting_subtitle: "Catchy tagline"
    columns:
      - title: "Column 1"
        color_role: "primary"
        body: "Description text"
    proof_point:
      client: "Client Name"
      text: "What we achieved"
```

### 2. Generate

```bash
python scripts/generate.py briefs/my-brief.yaml
```

### 3. Review and iterate

Edit the YAML and regenerate. The brief is the single source of truth for content.

## Available Slide Types

| Type | Description | Key fields |
|------|-------------|------------|
| `title` | Title slide with red accent bar | title, subtitle, tagline, bottom_bar |
| `section_divider` | Section break | title, subtitle |
| `three_column` | 3 columns with accent bars | title, handwriting_subtitle, columns[], proof_point |
| `content_with_metrics` | Left text + right metric cards | title, body_lines[], metrics[], proof_point |
| `two_column_compare` | Side-by-side comparison | title, left{title, items}, right{title, items}, proof_point |
| `stat_cards` | Row of stat cards | title, stats[{headline, description}], proof_point |
| `framework_columns` | Letter→phase roadmap | title, steps[{letter, title, phase_label, phase_title, description}] |
| `phase_with_data` | Numbered phase items | phase_num, data_letter, data_label, items[{title, description}], proof_point |
| `card_grid` | 2xN numbered card grid | title, cards[{title, description}], proof_point |
| `diagram_slide` | Embedded diagram image | title, subtitle, diagram_path, proof_point |
| `timeline` | Weekly roadmap with activities | title, handwriting_subtitle, weeks[{label, activities[], highlight}], milestone |
| `closing` | CTA closing slide | title, subtitle, contact_lines[] |

## Brand System

Colors and fonts defined in `brand/config.json`. Reference colors by role in YAML:

- `primary` — brand red (#E82B23)
- `secondary` — dark (#242426)
- `accent` — soft red (#F2847F)
- `text` — body text (#242426)
- `subtitle` — grey (#666666)
- `white`, `accent_bg`, `proof_bg` — utility colors

Fonts: `title` (Outfit Bold), `body` (Outfit), `body_light` (Outfit Light), `handwriting` (Kalam), `fallback` (Open Sans)

## Proof Points

Every content slide supports an optional `proof_point` with `client` and `text`.
Pull these from `references/index.yaml` which indexes all project case studies by D.A.T.A. phase, slide type, tools, and capabilities.

## Architecture Diagrams

Created with D2 and rendered to PNG. Brand colors in `brand/d2-theme.d2`.

```bash
# Render a diagram
d2 --theme 0 --pad 40 diagrams/my-diagram.d2 diagrams/my-diagram.png

# Embed in a brief
# - type: diagram_slide
#   title: "Architecture Overview"
#   diagram_path: "diagrams/my-diagram.png"
```

D2 style conventions:
- Red (#E82B23) for MR-delivered components (IDR, Golden Record)
- Dark (#242426) for infrastructure containers (DWH, activation platforms)
- Light (#FAFAFA) for external data sources
- `direction: right` for data flows, `direction: down` for stacks

## Google Slides / Drive (GWS CLI)

Requires OAuth credentials in `.env`:
```bash
source .env
gws auth login  # opens browser for authorization
```

Upload and convert PPTX:
```bash
gws drive +upload output/deck.pptx --parent <FOLDER_ID>
```

Staging folder ID: `18eOsPo1E5owdjWCyS1AbAt6fImZYP6fp`

## Chrome DevTools MCP

Configured in `.mcp.json` for visual QA. Use `/review-deck` skill to screenshot and inspect presentations in Google Slides via Chrome.

## Skills

| Skill | Purpose |
|-------|---------|
| `/new-deck [topic]` | Create a full presentation from a brief or topic |
| `/add-reference [project]` | Index a new project into the reference library |
| `/diagram [description]` | Create an architecture diagram with D2 |
| `/review-deck [id-or-path]` | Visual QA via Chrome DevTools MCP |

## What's Gitignored

Binary files and secrets are excluded from git:
- `.env` — OAuth credentials
- `.venv/` — Python virtual environment
- `.claude/` — Claude Code skills (local only)
- `output/` — generated PPTX files
- `templates/*.pptx` — source template files
- `references/**/*.pdf` and `*.pptx` — project case study files
- `*.pptx`, `*.pdf` — all binary docs

`references/index.yaml` IS tracked — it contains the extracted proof points and metadata.
