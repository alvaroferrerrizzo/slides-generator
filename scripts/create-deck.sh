#!/bin/bash
# Create a new Google Slides presentation
# Usage: ./create-deck.sh <title>

set -euo pipefail

TITLE="${1:?Usage: $0 <title>}"

echo "Creating presentation: $TITLE"

RESULT=$(gws slides presentations create \
  --json "{\"title\": \"$TITLE\"}")

PRESENTATION_ID=$(echo "$RESULT" | python3 -c "import sys,json; print(json.load(sys.stdin)['presentationId'])")

echo "Created presentation: $PRESENTATION_ID"
echo "URL: https://docs.google.com/presentation/d/$PRESENTATION_ID/edit"
echo "$PRESENTATION_ID"
