#!/bin/bash
# Prefer Report API sync; fall back to legacy XLS sync.py if API config missing.
set -e
cd /workspace/sve_feed
if [ -f .report_api.json ]; then
  python3 sync_api.py "$@"
else
  python3 sync.py "$@"
fi
