#!/bin/bash
# Extract a Google Slides presentation into a reusable JSON template
# Usage: ./extract-template.sh <presentation-id> <template-name>

set -euo pipefail

PRESENTATION_ID="${1:?Usage: $0 <presentation-id> <template-name>}"
TEMPLATE_NAME="${2:?Usage: $0 <presentation-id> <template-name>}"

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
PROJECT_DIR="$(dirname "$SCRIPT_DIR")"
OUTPUT_DIR="$PROJECT_DIR/templates"

echo "Extracting presentation: $PRESENTATION_ID"

# Get full presentation structure
gws slides presentations get \
  --params "{\"presentationId\": \"$PRESENTATION_ID\"}" \
  --format json > "$OUTPUT_DIR/${TEMPLATE_NAME}.json"

echo "Template saved to: $OUTPUT_DIR/${TEMPLATE_NAME}.json"
echo "Slides count: $(cat "$OUTPUT_DIR/${TEMPLATE_NAME}.json" | python3 -c "import sys,json; print(len(json.load(sys.stdin).get('slides',[])))")"
