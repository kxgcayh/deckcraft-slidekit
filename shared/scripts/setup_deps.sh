#!/usr/bin/env bash
# Dependency installer for slide-deck AI skills (Unix/macOS)
set -e

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"

echo "=== Slide Deck Skills: Dependency Setup ==="

# Check uv, which provides Python and the packages each script declares
if ! command -v uv &>/dev/null; then
    echo "ERROR: uv not found. Install it from https://docs.astral.sh/uv/" >&2
    exit 1
fi
echo "✓ $(uv --version)"
for script in extract_template convert_to_markdown create_template generate_deck; do
    uv sync --quiet --script "$SCRIPT_DIR/$script.py" || exit 3
done
echo "✓ Python packages installed"

# Check Node.js
if ! command -v node &>/dev/null; then
    echo "ERROR: Node.js not found. Install Node.js 18+ from https://nodejs.org" >&2
    exit 2
fi
echo "✓ Node.js: $(node --version)"

# Install npm packages
echo "Installing npm packages (pptxgenjs, uuid)..."
cd "$SCRIPT_DIR"
npm install --quiet
if ! node -e "require('pptxgenjs')" 2>/dev/null; then
    echo "ERROR: pptxgenjs installation failed." >&2
    exit 4
fi
echo "✓ pptxgenjs installed"

echo ""
echo "=== Setup complete. All dependencies ready. ==="
