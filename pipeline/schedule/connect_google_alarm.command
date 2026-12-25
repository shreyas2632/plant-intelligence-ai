#!/bin/bash
# Double-click after the Google script is deployed. It asks for the address, tests it and switches the reports to it.
cd "$(dirname "$0")/.." || exit 1
export PATH="/opt/anaconda3/bin:/usr/local/bin:/opt/homebrew/bin:$PATH"
python3 code/connect_alarm.py
read -r -p "Press Enter to close."
