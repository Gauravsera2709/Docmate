#!/bin/bash
# DocXMate — Mac / Linux start script

set -e
cd "$(dirname "$0")/backend"

echo ""
echo " ============================================="
echo "  DocXMate | AI Thesis Writing Platform"
echo " ============================================="
echo ""

# ── Find Python ───────────────────────────────
PYTHON_CMD=""
for cmd in python3 python py; do
    if command -v "$cmd" &>/dev/null; then
        VERSION=$($cmd --version 2>&1)
        if echo "$VERSION" | grep -q "Python 3"; then
            PYTHON_CMD="$cmd"
            break
        fi
    fi
done

if [ -z "$PYTHON_CMD" ]; then
    echo " [ERROR] Python 3 not found."
    echo ""
    echo " Install it:"
    echo "   Mac:   brew install python3"
    echo "          or download from https://www.python.org"
    echo "   Linux: sudo apt install python3 python3-pip"
    echo ""
    exit 1
fi

PY_VERSION=$($PYTHON_CMD --version 2>&1)
echo " [OK] $PY_VERSION"

# ── Create data folder ────────────────────────
mkdir -p ../data

# ── Handle .env ──────────────────────────────
if [ ! -f ".env" ]; then
    if [ -f ".env.example" ]; then
        cp .env.example .env
    else
        printf "ANTHROPIC_API_KEY=sk-ant-api03-PASTE-YOUR-KEY-HERE\nPORT=5000\nNODE_ENV=development\nRATE_LIMIT_FREE=20\n" > .env
    fi
    echo " [OK] Created .env file"
fi

# ── Check API key ─────────────────────────────
if grep -q "PASTE-YOUR-KEY-HERE" .env 2>/dev/null; then
    echo ""
    echo " ============================================="
    echo "  ADD YOUR API KEY"
    echo " ============================================="
    echo ""
    echo "  1. Go to: https://console.anthropic.com"
    echo "  2. Sign up free > API Keys > Create Key"
    echo "  3. Copy the key (starts with sk-ant-...)"
    echo "  4. Open: backend/.env in any text editor"
    echo "  5. Replace PASTE-YOUR-KEY-HERE with your key"
    echo "  6. Save and run ./start.sh again"
    echo ""
    echo " ============================================="
    echo ""
    read -p " Start anyway without AI? (y/N): " CONT
    if [[ "$CONT" != "y" && "$CONT" != "Y" ]]; then
        echo " Exiting. Add your key and try again."
        exit 0
    fi
fi

# ── Install packages ──────────────────────────
echo " Checking packages..."
if ! $PYTHON_CMD -c "import flask, jwt, docx, requests" 2>/dev/null; then
    echo " Installing packages (one-time, ~1 min)..."
    $PYTHON_CMD -m pip install flask PyJWT python-docx requests --quiet --break-system-packages 2>/dev/null \
    || $PYTHON_CMD -m pip install flask PyJWT python-docx requests --quiet --user
    echo " [OK] Packages installed"
else
    echo " [OK] All packages ready"
fi

# ── Get port ──────────────────────────────────
PORT=$(grep "^PORT=" .env 2>/dev/null | cut -d= -f2 | tr -d ' ')
PORT=${PORT:-5000}

# Check if port is free, try next if not
if lsof -Pi :$PORT -sTCP:LISTEN -t >/dev/null 2>&1; then
    echo " [WARN] Port $PORT busy, switching to 5001"
    PORT=5001
    sed -i.bak "s/^PORT=.*/PORT=5001/" .env
fi

# ── Auto-open browser (background) ────────────
(sleep 2.5 && open "http://localhost:$PORT" 2>/dev/null || xdg-open "http://localhost:$PORT" 2>/dev/null || echo "") &

# ── Start server ──────────────────────────────
clear
echo ""
echo " ============================================="
echo "  DocXMate is running!"
echo " ============================================="
echo ""
echo "  Open: http://localhost:$PORT"
echo ""
echo "  Your browser should open automatically."
echo "  Press Ctrl+C to stop."
echo " ============================================="
echo ""

$PYTHON_CMD server.py
