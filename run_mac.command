#!/bin/bash
# ─────────────────────────────────────────────────────────────
# Eval Viewer — One-Click Launcher for macOS
# Double-click this file to start the app. No setup needed.
# ─────────────────────────────────────────────────────────────

# Move to the folder where this script lives
cd "$(dirname "$0")"

echo "============================================"
echo "  Eval Viewer — Starting up..."
echo "============================================"
echo ""

# --- 1. Check / install uv (fast Python package manager) ---
if ! command -v uv &> /dev/null; then
    echo "[1/3] Installing uv (Python package manager)..."
    curl -LsSf https://astral.sh/uv/install.sh | sh
    # Add uv to PATH for this session
    export PATH="$HOME/.local/bin:$HOME/.cargo/bin:$PATH"
    if ! command -v uv &> /dev/null; then
        echo ""
        echo "ERROR: Could not install uv automatically."
        echo "Please install it manually: https://docs.astral.sh/uv/getting-started/installation/"
        echo ""
        read -p "Press Enter to close..."
        exit 1
    fi
    echo "  uv installed successfully."
else
    echo "[1/3] uv is already installed."
fi

# --- 2. Install dependencies ---
echo "[2/3] Installing Python dependencies (this may take a moment the first time)..."
uv pip install --system -r requirements.txt --quiet 2>/dev/null || \
uv pip install -r requirements.txt --quiet 2>/dev/null || \
uv run pip install -r requirements.txt --quiet 2>/dev/null

# --- 3. Launch the app ---
echo "[3/3] Launching the Eval Viewer..."
echo ""
echo "  The app will open in your browser automatically."
echo "  If it doesn't, go to: http://localhost:8501"
echo ""
echo "  To stop the app, close this window or press Ctrl+C."
echo "============================================"
echo ""

uv run streamlit run sxs_eval_viewer.py
