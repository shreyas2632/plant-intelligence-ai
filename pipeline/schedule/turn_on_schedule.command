#!/bin/bash
# Double-click to run the intake every morning at 06:35, 07:05, 08:05 and 09:05 on this Mac.
# If the Mac is asleep at those times, macOS runs it once when the Mac wakes. It also runs once now, as a test.
P="$(cd "$(dirname "$0")/.." && pwd)"; F="$HOME/Library/LaunchAgents/com.plantintelligence.intake.plist"; E="$HOME/Library/Logs/plant_intake_errors.txt"
mkdir -p "$P/logs"; exec > >(tee "$P/logs/schedule_setup.txt") 2>&1
PY="$(command -v python3)"; echo "Python: $PY"
"$PY" -c "import openpyxl, sys; print('Python', sys.version.split()[0], 'openpyxl', openpyxl.__version__)" || { echo "openpyxl is missing. Run: python3 -m pip install openpyxl"; exit 1; }
mkdir -p "$HOME/Library/LaunchAgents" "$HOME/Library/Logs"
"$PY" - "$P" "$F" "$(dirname "$PY")" "$E" <<'PYEND'
import plistlib, sys
p, f, py, err = sys.argv[1:]
plistlib.dump({'Label': 'com.plantintelligence.intake', 'ProgramArguments': ['/bin/bash', p + '/run_intake.command'], 'EnvironmentVariables': {'PATH': py + ':/usr/bin:/bin:/usr/sbin:/sbin'}, 'StandardErrorPath': err, 'StandardOutPath': err, 'StartCalendarInterval': [{'Hour': h, 'Minute': m} for h, m in ((6, 35), (7, 5), (8, 5), (9, 5))]}, open(f, 'wb'))
PYEND
launchctl bootout "gui/$(id -u)" "$F" 2>/dev/null; sleep 1; : > "$E"
if launchctl bootstrap "gui/$(id -u)" "$F"; then echo "Schedule is on."; else echo "The schedule could not be turned on."; exit 1; fi
B=$(cat "$P/logs/schedule_output.txt" 2>/dev/null | wc -c)
launchctl kickstart "gui/$(id -u)/com.plantintelligence.intake"; sleep 20
A=$(cat "$P/logs/schedule_output.txt" 2>/dev/null | wc -c)
if [ "$A" -gt "$B" ]; then echo "TEST RUN OK: the scheduled job can read this folder."; else echo "TEST RUN FAILED: macOS blocked the scheduled job or it stopped. Details:"; cat "$E"; fi
