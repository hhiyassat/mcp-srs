#!/bin/bash
# SRS Builder — Mac / Linux startup script

set -e
SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
cd "$SCRIPT_DIR"

# Check Node.js
if ! command -v node &>/dev/null; then
  echo "❌  Node.js not found. Install from https://nodejs.org (v18+)"
  exit 1
fi

NODE_VER=$(node -e "process.stdout.write(process.version)")
echo "✓  Node.js $NODE_VER"

# Install deps if needed
if [ ! -d "node_modules" ]; then
  echo "📦  Installing dependencies..."
  npm install --omit=dev
fi

# Optional: load .env if present
if [ -f ".env" ]; then
  echo "📄  Loading .env"
  set -a; source .env; set +a
fi

echo ""
echo "🚀  Starting SRS Builder..."
echo ""
node server.js
