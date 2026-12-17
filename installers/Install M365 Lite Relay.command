#!/bin/bash
# Double-click on macOS. Runs the shared installer, then waits so you can read the result.
"$(dirname "$0")/install.sh" "$@"
echo ""
read -r -p "Press Enter to close..."
