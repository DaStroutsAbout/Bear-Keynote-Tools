#!/bin/sh
# Compile the readable sources in src/ into the .scpt files people run.
# The .applescript files are the source of truth (they show up in git diffs);
# the .scpt files are what gets copied to the Desktop and the plugin.
# Usage: ./build.sh
set -e
cd "$(dirname "$0")"
for src in src/*.applescript; do
	name=$(basename "$src" .applescript)
	osacompile -o "$name.scpt" "$src"
	echo "Built $name.scpt"
done
