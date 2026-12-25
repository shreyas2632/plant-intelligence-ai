#!/bin/bash
launchctl bootout "gui/$(id -u)" "$HOME/Library/LaunchAgents/com.plantintelligence.intake.plist" && echo "Schedule is off."
