# Slides Generator

Generate on-brand corporate presentations from YAML briefs using the Massive Rocket brand system.

## Quick Start

```bash
# Activate the venv
source .venv/bin/activate

# Generate a deck from a YAML brief
python scripts/generate.py briefs/cdp-migration.yaml

# With custom output path
python scripts/generate.py briefs/cdp-migration.yaml -o output/custom_name.pptx

# With different brand config
python scripts/generate.py briefs/my-brief.yaml --brand brand/config.json
```

## Project Structure

```
engine/                  # Reusable presentation engine (Python package)
  __init__.py
  brand.py               # Loads brand/config.json into BrandConfig
  helpers.py             # Low-level pptx shape primitives
  layouts.py             # Slide layout builders (title, phase, cards, etc.)
  builder.py             # YAML brief parser + layout dispatch

briefs/                  # YAML brief files (one per deck)
  cdp-migration.yaml     # CDP Migration Sales Deck

brand/                   # Brand assets and config
  config.json            # Colors, fonts, logo, slide dimensions
  guidelines.md          # Brand guidelines reference
  logo.png               # Company logo (add your own)

references/              # Project case studies for proof points
  justeat/               # Just Eat — Project Data Ignite
  elf/                   # e.l.f. Cosmetics — IDR, Golden Record, Hightouch
  rtl/                   # RTL+ — Strategy Paper

templates/               # Source PPTX templates from existing presentations

scripts/
  generate.py            # CLI: generate a deck from a YAML brief
  build_cdp_deck.py      # Legacy wrapper for CDP deck
  extract-template.sh    # Pull a Google Slides deck → JSON template
  create-deck.sh         # Create a new Google Slides deck
  preview.sh             # Open a deck in Chrome

output/                  # Generated PPTX files
```

## Creating a New Deck

### 1. Write a brief

Create a new YAML file in `briefs/`. The brief defines every slide:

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
      # ... more columns
    proof_point:
      client: "Client Name"
      text: "What we achieved"

  # ... more slides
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
| `title` | Dark hero title slide | title, subtitle, tagline, bottom_bar |
| `section_divider` | Dark section break | title, subtitle |
| `three_column` | 3 columns with accent bars | title, handwriting_subtitle, columns[], proof_point |
| `content_with_metrics` | Left text + right metric cards | title, body_lines[], metrics[], proof_point |
| `two_column_compare` | Side-by-side comparison | title, left{title, items}, right{title, items}, proof_point |
| `stat_cards` | Row of stat cards | title, stats[{headline, description}], proof_point |
| `framework_columns` | Letter→phase roadmap | title, steps[{letter, title, phase_label, phase_title, description}] |
| `phase_with_data` | Numbered phase items | phase_num, data_letter, data_label, items[{title, description}], proof_point |
| `card_grid` | 2xN numbered card grid | title, cards[{title, description}], proof_point |
| `diagram_slide` | Embedded diagram image | title, subtitle, diagram_path, proof_point |
| `closing` | Dark CTA slide | title, subtitle, contact_lines[] |

## Brand System

Colors and fonts are defined in `brand/config.json`. In YAML briefs, reference colors by role name:

- `primary` — brand red (#E82B23)
- `secondary` — dark (#242426)
- `accent` — soft red (#F2847F)
- `text` — body text (#242426)
- `subtitle` — grey (#666666)
- `white`, `accent_bg`, `proof_bg` — utility colors

Fonts: `title` (Outfit Bold), `body` (Outfit), `body_light` (Outfit Light), `handwriting` (Kalam), `fallback` (Open Sans)

## Proof Points

Every content slide supports an optional `proof_point` with `client` and `text`. Pull these from the project references in `references/`.

## Google Slides API (GWS CLI)

For pushing decks to Google Slides:
- Colors use RGB floats (0.0-1.0), not hex
- Font sizes in PT, positions in EMU (1 inch = 914400 EMU)
- Standard slide: 10" × 5.625" (16:9)
- Use `gws slides presentations batchUpdate` with `--json` for the request body

## Architecture Diagrams

Diagrams are created using D2 and rendered to PNG for embedding in slides.

```bash
# Create a D2 file in diagrams/
# Render to PNG
d2 --theme 0 --pad 40 diagrams/my-diagram.d2 diagrams/my-diagram.png

# Embed in a brief
# - type: diagram_slide
#   title: "Architecture Overview"
#   diagram_path: "diagrams/my-diagram.png"
```

Use `/diagram` skill or see `brand/d2-theme.d2` for color reference.
See `diagrams/test-cdp-architecture.d2` for a working example.

## Skills

| Skill | Purpose |
|-------|---------|
| `/new-deck [topic]` | Create a full presentation from a brief or topic |
| `/add-reference [project]` | Index a new project into the reference library |
| `/diagram [description]` | Create an architecture diagram with D2 |
| `/review-deck [id-or-path]` | Visual QA via Chrome DevTools MCP — screenshot and review slides |

## Dependencies

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install python-pptx pyyaml Pillow
brew install d2  # for architecture diagrams
```
