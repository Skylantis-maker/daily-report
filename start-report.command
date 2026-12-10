#!/bin/bash
set -e
cd "$(dirname "$0")"
exec python3 report_server.py --ask-key --open
