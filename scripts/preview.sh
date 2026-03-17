#!/bin/bash
# Open a presentation in Chrome for DevTools inspection
# Usage: ./preview.sh <presentation-id>

set -euo pipefail

PRESENTATION_ID="${1:?Usage: $0 <presentation-id>}"
URL="https://docs.google.com/presentation/d/$PRESENTATION_ID/edit"

echo "Opening presentation in Chrome: $URL"
open -a "Google Chrome" "$URL"
