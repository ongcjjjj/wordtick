#!/bin/bash

set -euo pipefail

WORD_SIDELOAD_DIR="$HOME/Library/Containers/com.microsoft.Word/Data/Documents/wef"
WORD_WEF_CACHE_DIR="$HOME/Library/Containers/com.microsoft.Word/Data/Library/Application Support/Microsoft/Office/16.0/Wef"
OSF_WEBHOST_GROUP_DIR="$HOME/Library/Group Containers/UBF8T346G9.OfficeOsfWebHost"
OSF_WEBHOST_CONTAINER_DIR="$HOME/Library/Containers/com.Microsoft.OsfWebHost/Data"

clear_dir() {
    local dir="$1"
    if [ -d "$dir" ]; then
        rm -rf "$dir"
    fi
    mkdir -p "$dir"
}

echo "Clearing Word sideload manifest directory..."
clear_dir "$WORD_SIDELOAD_DIR"

echo "Clearing Word Wef cache..."
clear_dir "$WORD_WEF_CACHE_DIR"

echo "Clearing Office web host cache (Group Containers)..."
clear_dir "$OSF_WEBHOST_GROUP_DIR"

echo "Clearing Office web host cache (Containers)..."
clear_dir "$OSF_WEBHOST_CONTAINER_DIR"

echo "Done."
echo "Next:"
echo "1. Run: npm run sideload:mac"
echo "2. Keep: npm run start"
echo "3. Restart Word"
echo "4. Open a normal .docx"
echo "5. Use Home > Add-ins"
