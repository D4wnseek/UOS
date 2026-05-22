#!/usr/bin/env sh
set -eu

SCRIPT_DIR="$(CDPATH= cd -- "$(dirname -- "$0")" && pwd)"
cd "$SCRIPT_DIR"

if [ -d "$SCRIPT_DIR/.vendor" ]; then
    if [ "${PYTHONPATH:-}" = "" ]; then
        export PYTHONPATH="$SCRIPT_DIR/.vendor"
    else
        export PYTHONPATH="$SCRIPT_DIR/.vendor:$PYTHONPATH"
    fi
fi

if [ ! -f "$SCRIPT_DIR/generate_weekly_report.py" ]; then
    echo "Missing script: $SCRIPT_DIR/generate_weekly_report.py" >&2
    exit 1
fi

OUTPUT_FILE="${1:-}"

if command -v python3 >/dev/null 2>&1; then
    PYTHON_CMD="python3"
elif command -v python >/dev/null 2>&1; then
    PYTHON_CMD="python"
else
    echo "Python 3 was not found." >&2
    exit 1
fi

if [ "$OUTPUT_FILE" = "" ]; then
    "$PYTHON_CMD" "$SCRIPT_DIR/generate_weekly_report.py"
else
    "$PYTHON_CMD" "$SCRIPT_DIR/generate_weekly_report.py" --output "$OUTPUT_FILE"
fi
