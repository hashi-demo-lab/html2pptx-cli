#!/usr/bin/env bash
# Authoritative OOXML validation via the Microsoft Open XML SDK (OpenXmlValidator)
# — the deterministic "will PowerPoint prompt to repair?" gate.
#
# Usage: scripts/validate-openxml.sh <file.pptx> [--json] [--office 2021]
set -euo pipefail

here="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
proj="$here/tools/ooxml-validate"

if ! command -v dotnet >/dev/null 2>&1; then
  echo "dotnet not found. Install with: brew install dotnet" >&2
  exit 2
fi

# Build once into tools/ooxml-validate/bin; reuse the published dll afterwards.
dll="$proj/bin/Release/net10.0/ooxml-validate.dll"
if [[ ! -f "$dll" ]]; then
  dotnet build -c Release "$proj/ooxml-validate.csproj" >/dev/null
fi

exec dotnet "$dll" "$@"
