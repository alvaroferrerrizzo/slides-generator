# Slides Generator

This project generates on-brand corporate presentations using Google Slides API via the GWS CLI.

## Tools

- **GWS CLI** (`gws slides`): Create, read, and update Google Slides presentations
- **Chrome DevTools MCP**: Preview and visually inspect presentations in Chrome
- **Brand config** (`brand/config.json`): Company colors, fonts, logo, and layout rules

## Workflow

1. **Extract templates**: Use `scripts/extract-template.sh <presentation-id> <name>` to pull existing presentations into `templates/` as JSON
2. **Read brand config**: Always load `brand/config.json` before generating any slides
3. **Create presentation**: Use `gws slides presentations create` to make a new deck
4. **Build slides**: Use `gws slides presentations batchUpdate` to add slides with content, applying brand colors/fonts/logo from config
5. **Preview**: Open in Chrome and use DevTools MCP to screenshot/inspect the result

## Brand Rules

When generating slides, ALWAYS:
- Use colors from `brand/config.json` (convert hex to RGB objects for the Slides API: `{"red": 0.0-1.0, "green": 0.0-1.0, "blue": 0.0-1.0}`)
- Apply the correct font families from config
- Place the logo according to the layout rules
- Follow any additional guidelines in `brand/guidelines.md`

## Google Slides API Notes

- Colors in the Slides API use RGB floats (0.0 to 1.0), not hex. Convert hex from brand config accordingly.
- Font sizes are in PT (points) units with magnitude.
- Page elements use EMU (English Metric Units) for positioning: 1 inch = 914400 EMU, 1 pt = 12700 EMU.
- Standard slide dimensions: 10 inches wide x 5.625 inches tall (widescreen 16:9).
- The `batchUpdate` endpoint accepts an array of requests — batch multiple operations into a single call.
- Use `presentationId` in `--params` for get/batchUpdate, and `--json` for the request body in batchUpdate/create.

## Template Structure

Templates in `templates/` are raw JSON exports from Google Slides. When using a template:
1. Analyze its slide structure (layouts, element positions, text styles)
2. Replicate the structure in new presentations, substituting content and applying brand config
3. Do NOT copy objectIds — generate new ones or let the API assign them

## File Layout

```
brand/
  config.json       - Brand colors, fonts, logo config
  logo.png          - Company logo
  guidelines.md     - Brand guidelines reference
templates/
  *.json            - Extracted presentation templates
scripts/
  extract-template.sh  - Pull a deck into a template
  create-deck.sh       - Create a new blank deck
  preview.sh           - Open a deck in Chrome
```
