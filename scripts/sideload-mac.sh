#!/bin/bash

set -euo pipefail

PROJECT_DIR="$(cd "$(dirname "$0")/.." && pwd)"
MANIFEST_SRC="$PROJECT_DIR/manifest.xml"
WEF_DIR="$HOME/Library/Containers/com.microsoft.Word/Data/Documents/wef"
MANIFEST_ID="8B5A5C3D-7E4F-4A2B-9C1D-5F8E3B2A1D0C"
MANIFEST_DEST="$WEF_DIR/$MANIFEST_ID.manifest.xml"

mkdir -p "$WEF_DIR"

if cmp -s "$MANIFEST_SRC" "$MANIFEST_DEST" 2>/dev/null; then
    echo "Manifest already up to date:"
    echo "$MANIFEST_DEST"
else
    cp -f "$MANIFEST_SRC" "$MANIFEST_DEST"
    echo "Copied manifest to:"
    echo "$MANIFEST_DEST"
fi

echo
echo "Next:"
echo "1. Keep 'npm run start' running"
echo "2. Restart Word"
echo "3. Open a normal document"
echo "4. Insert -> My Add-ins -> WordAI"
