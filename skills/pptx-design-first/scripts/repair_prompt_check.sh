#!/bin/bash
# usage: repair_prompt_check.sh file.pptx...
# Opens a COPY of each file in Mac PowerPoint (background, like Finder) and reports REPAIR_PROMPT or NO_PROMPT.
# - Work on copies in a scratch folder: the check closes the document without saving, but PowerPoint may create lock files.
# - The prompt is intermittent. NO_PROMPT on one trial proves nothing. Run at least 3 trials on fresh copies, and compare with a
#   control that is known to open cleanly (for example the deck the user repaired and saved).
# - It closes only the document it opened, by exact name. Never use "close every presentation": the user may have other decks open.
# - Do not take screenshots to look for the dialog: the screen can show private content (meetings, other people's files).
HERE="$(cd "$(dirname "$0")" && pwd)"
for f in "$@"; do
  base="$(basename "$f")"
  open -g -a "Microsoft PowerPoint" "$f"
  verdict="NO_PROMPT"
  for i in $(seq 1 16); do
    sleep 0.5
    r="$(osascript "$HERE/dialog_tools.applescript" check "$base" 2>&1 | head -1)"
    case "$r" in REPAIR_PROMPT*) verdict="REPAIR_PROMPT"; break;; esac
  done
  sleep 1.5
  osascript -e "tell application \"Microsoft PowerPoint\" to close presentation \"$base\" saving no" >/dev/null 2>&1
  echo "$(date +%H:%M:%S) $base: $verdict"
done
