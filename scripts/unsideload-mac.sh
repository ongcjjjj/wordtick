#!/bin/bash

set -euo pipefail

WEF_DIR="$HOME/Library/Containers/com.microsoft.Word/Data/Documents/wef"
MANIFEST_ID="8B5A5C3D-7E4F-4A2B-9C1D-5F8E3B2A1D0C"
MANIFEST_DEST="$WEF_DIR/$MANIFEST_ID.manifest.xml"

if [ -f "$MANIFEST_DEST" ]; then
    rm "$MANIFEST_DEST"
    echo "Removed manifest:"
    echo "$MANIFEST_DEST"
else
    echo "Manifest not found:"
    echo "$MANIFEST_DEST"
fi
