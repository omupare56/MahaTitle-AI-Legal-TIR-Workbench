#!/bin/bash

cd "$(dirname "$0")" || exit 1

echo "Starting MahaTitle Workbench..."

if [ -x ".venv/bin/python" ]; then
    PYTHON=".venv/bin/python"
elif command -v python3 >/dev/null 2>&1; then
    PYTHON="python3"
else
    echo "Python 3 not found."
    read -r -p "Press Enter to close..."
    exit 1
fi

if [ ! -f "RUN_WORKBENCH.py" ]; then
    echo "RUN_WORKBENCH.py not found!"
    read -r -p "Press Enter to close..."
    exit 1
fi

"$PYTHON" RUN_WORKBENCH.py

echo
echo "Workbench process finished."
read -r -p "Press Enter to close..."
