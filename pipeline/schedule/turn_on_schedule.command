#!/bin/bash
# Double-click to run the intake every morning at 06:35, 07:05, 08:05 and 09:05 on this Mac.
# If the Mac is asleep at those times, macOS runs it once when the Mac wakes.
P="$(cd "$(dirname "$0")/.." && pwd)"; F="$HOME/Library/LaunchAgents/com.plantintelligence.intake.plist"
python3 -c "import openpyxl" 2>/dev/null || { echo "openpyxl is missing. Run: python3 -m pip install openpyxl"; exit 1; }
mkdir -p "$HOME/Library/LaunchAgents"
python3 - "$P" "$F" <<'PY'
import plistlib, sys
p, f = sys.argv[1:]
plistlib.dump({'Label': 'com.plantintelligence.intake', 'ProgramArguments': ['/bin/bash', p + '/run_intake.command'], 'StartCalendarInterval': [{'Hour': h, 'Minute': m} for h, m in ((6, 35), (7, 5), (8, 5), (9, 5))]}, open(f, 'wb'))
PY
launchctl bootout "gui/$(id -u)" "$F" 2>/dev/null
launchctl bootstrap "gui/$(id -u)" "$F" && echo "Schedule is on." || echo "The schedule could not be turned on."
