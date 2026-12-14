#!/bin/sh
# Build the BEAR Keynote Tools folder (the thing that goes in Dropbox) and
# the stand-alone .scpt files.
#   dist/BEAR Keynote Tools/
#     BEAR Keynote Tools.app              the app inspectors double-click
#     Program Files/                      the program the app runs + arrows
#     How to use BEAR Keynote Tools.html
#     Hotkeys (optional)/bear_keynote.lua
# The .applescript files in src/ are the source of truth (they show in git
# diffs); everything in dist/ and the .scpt files are built from them.
# Usage: ./build.sh
set -e
cd "$(dirname "$0")"

# stand-alone scripts (Re-Inspection Tools 2.3 is a stopgap until 3.0 is in use)
osacompile -o "Re-Inspection Tools 2.3.scpt" "src/Re-Inspection Tools 2.3.applescript"
echo "Built Re-Inspection Tools 2.3.scpt"

OUT="dist/BEAR Keynote Tools"
APP="$OUT/BEAR Keynote Tools.app"
rm -rf "$OUT"
mkdir -p "$OUT/Program Files/Arrows" "$OUT/Hotkeys (optional)"

osacompile -o "$OUT/Program Files/BEAR Keynote Tools engine.scpt" "src/BEAR Keynote Tools engine.applescript"
cp assets/Arrows/*.png "$OUT/Program Files/Arrows/"

osacompile -o "$APP" "src/app/BEAR Keynote Tools.applescript"
# a copy of the program inside the app too, in case the app is moved alone
mkdir -p "$APP/Contents/Resources/Program Files"
cp -R "$OUT/Program Files/" "$APP/Contents/Resources/Program Files/"
if [ -f assets/AppIcon.icns ]; then cp assets/AppIcon.icns "$APP/Contents/Resources/applet.icns"; fi
PL="$APP/Contents/Info.plist"
plutil -replace CFBundleIdentifier -string "com.beareng.keynote-tools" "$PL"
plutil -replace CFBundleName -string "BEAR Keynote Tools" "$PL"
plutil -replace CFBundleShortVersionString -string "3.0" "$PL"
plutil -replace NSAppleEventsUsageDescription -string "BEAR Keynote Tools organizes the photos, labels and pages of your Keynote report." "$PL"
xattr -cr "$APP"
codesign --force --deep -s - "$APP"
echo "Built $APP"

if [ -f "docs/How to use BEAR Keynote Tools.html" ]; then cp "docs/How to use BEAR Keynote Tools.html" "$OUT/"; fi
cp hammerspoon/bear_keynote.lua "$OUT/Hotkeys (optional)/"
./shortcuts/make_shortcuts.sh "$OUT/Hotkeys (optional)/Shortcuts"
echo "Built the five hotkey shortcuts"
echo "Built $OUT"
