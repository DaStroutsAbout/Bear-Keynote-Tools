#!/bin/zsh
# Builds the five signed Apple Shortcuts (the hotkeys) into $1.
# Each one loads the shared program from Dropbox, so updates there reach
# everyone with nothing to re-add.
set -e
OUT="$1"; mkdir -p "$OUT"
TMP=$(mktemp -d)
make_one() {   # name program
  local name="$1" prog="$2"
  local script='E=""
for d in "$HOME"/Library/CloudStorage/Dropbox*/"CA Completed Inspections/BEAR Keynote Tools/Program Files" "$HOME/Applications/BEAR Keynote Tools/Program Files"; do
  [ -f "$d/BEAR Keynote Tools engine.scpt" ] && E="$d/BEAR Keynote Tools engine.scpt" && break
done
[ -z "$E" ] && { osascript -e "display notification \"Couldn'"'"'t find BEAR Keynote Tools in Dropbox\" with title \"BEAR Keynote Tools\""; exit 1; }
/bin/cat "$E" > /dev/null
/usr/bin/osascript -e "on run argv" -e "set E to load script (POSIX file (item 1 of argv))" -e "return E'"'"'s cli_main(argv)" -e "end run" "$E" '"$prog"' > /dev/null'
  local p="$TMP/$name.plist"
  plutil -create xml1 "$p"
  plutil -insert WFWorkflowClientVersion -string "2607.0.2" "$p"
  plutil -insert WFWorkflowMinimumClientVersion -integer 900 "$p"
  plutil -insert WFWorkflowMinimumClientVersionString -string "900" "$p"
  plutil -insert WFWorkflowHasOutputFallback -bool NO "$p"
  plutil -insert WFWorkflowHasShortcutInputVariables -bool NO "$p"
  plutil -insert WFWorkflowIcon -json '{"WFWorkflowIconStartColor":4282601983,"WFWorkflowIconGlyphNumber":59511}' "$p"
  plutil -insert WFWorkflowImportQuestions -json '[]' "$p"
  plutil -insert WFWorkflowInputContentItemClasses -json '[]' "$p"
  plutil -insert WFWorkflowOutputContentItemClasses -json '[]' "$p"
  plutil -insert WFWorkflowTypes -json '["MenuBar"]' "$p"
  plutil -insert WFQuickActionSurfaces -json '[]' "$p"
  plutil -insert WFWorkflowActions -json '[]' "$p"
  plutil -insert WFWorkflowActions.0 -json '{"WFWorkflowActionIdentifier":"is.workflow.actions.runshellscript","WFWorkflowActionParameters":{}}' "$p"
  plutil -insert WFWorkflowActions.0.WFWorkflowActionParameters.Script -string "$script" "$p"
  plutil -insert WFWorkflowActions.0.WFWorkflowActionParameters.Shell -string "/bin/zsh" "$p"
  plutil -insert WFWorkflowActions.0.WFWorkflowActionParameters.InputMode -string "to stdin" "$p"
  plutil -convert binary1 -o "$TMP/$name.shortcut" "$p"
  shortcuts sign --mode anyone --input "$TMP/$name.shortcut" --output "$OUT/$name.shortcut" 2>/dev/null
}
make_one "BEAR 1 - Whole report" organize-all
make_one "BEAR 2 - This page" fix-slide
make_one "BEAR 3 - This page, manual order" fix-slide-keep
make_one "BEAR 4 - Condense" condense
make_one "BEAR 5 - Whole report, manual order" organize-all-keep
[ -n "$KEEP" ] && cp "$TMP"/*.plist "$KEEP"/; rm -rf "$TMP"
