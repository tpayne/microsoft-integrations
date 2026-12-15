#!/usr/bin/env bash
# Wrapper around the cross-platform Node build script.
set -euo pipefail
SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
exec node "$SCRIPT_DIR/scripts/build.mjs" "$@"
