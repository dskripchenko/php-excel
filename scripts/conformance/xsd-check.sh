#!/usr/bin/env bash
# Validate the workbook, styles, worksheets, drawings and charts of a workbook
# against the ECMA-376 Transitional schemas (scripts/fetch-ooxml-schemas.sh).
#
# Usage: scripts/conformance/xsd-check.sh [xlsx-file]
#   default: build/conformance/reference.xlsx
#
# Env: XMLLINT overrides the binary. Writes summary-xsd.md next to the input;
# exits non-zero on any invalid part.
set -euo pipefail

ROOT="$(cd "$(dirname "$0")/../.." && pwd)"
XLSX="${1:-$ROOT/build/conformance/reference.xlsx}"
XSD_DIR="$ROOT/.cache/ooxml-xsd"
XMLLINT="${XMLLINT:-xmllint}"

[ -f "$XSD_DIR/sml.xsd" ] || { echo "Schemas not cached - run scripts/fetch-ooxml-schemas.sh first" >&2; exit 2; }
[ -f "$XLSX" ] || { echo "Missing $XLSX - run scripts/conformance/generate.php first" >&2; exit 2; }

WORK="$(mktemp -d)"
trap 'rm -rf "$WORK"' EXIT
unzip -oq "$XLSX" -d "$WORK"

summary="$(dirname "$XLSX")/summary-xsd.md"
{
    echo "## OOXML schema validation - ECMA-376 Transitional (xmllint)"
    echo
    echo "| Part | Result |"
    echo "|---|---|"
} > "$summary"

fail=0
found=0
for part in "$WORK"/xl/workbook.xml "$WORK"/xl/styles.xml "$WORK"/xl/worksheets/sheet*.xml "$WORK"/xl/drawings/drawing*.xml "$WORK"/xl/charts/chart*.xml; do
    [ -f "$part" ] || continue
    found=$((found + 1))
    name="${part#"$WORK"/}"
    case "$name" in
        xl/drawings/*) schema="$XSD_DIR/dml-spreadsheetDrawing.xsd" ;;
        xl/charts/*) schema="$XSD_DIR/dml-chart.xsd" ;;
        *) schema="$XSD_DIR/sml.xsd" ;;
    esac
    if "$XMLLINT" --noout --schema "$schema" "$part" 2> "$WORK/err.txt"; then
        echo "PASS $name"
        echo "| $name | pass |" >> "$summary"
    else
        echo "FAIL $name" >&2
        sed 's/^/  /' "$WORK/err.txt" | head -8 >&2
        firstErr=$(head -1 "$WORK/err.txt" | sed 's/|/\\|/g' | cut -c1-200)
        echo "| $name | FAIL $firstErr |" >> "$summary"
        fail=1
    fi
done

[ "$found" -gt 0 ] || { echo "No SpreadsheetML parts found in $XLSX" >&2; exit 2; }

echo
cat "$summary"
exit "$fail"
