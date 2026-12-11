#!/bin/bash
# Run after regenerating CSE JSON under cse_deploy / cse_dash
set -e
ROOTS=("${@:-/workspace/cse_deploy /workspace/cse_dash}")
for r in "${ROOTS[@]}"; do
  [ -d "$r/api/cse" ] || continue
  python3 /workspace/cse_enrich_metrics.py "$r/api/cse" 2>/dev/null || true
  python3 /workspace/cse_build_recent.py "$r"
  python3 /workspace/cse_build_dash_slim.py "$r"
done
