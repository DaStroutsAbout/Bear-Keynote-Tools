# Bear Engineering Inspection Report Tools

A suite of AppleScript and Python tools for formatting and archiving Keynote-based foundation and drainage inspection reports at Bear Engineering. The formatting tools run from Script Editor as plain `.applescript` files and are designed for the Bear Engineering Keynote template. The Report Extractor is a standalone Python tool with its own launcher.

Full user documentation for the three formatting scripts is in **Inspection_Report_Tools_Guide.pdf**. The Report Extractor has its own guide, **Report_Extractor_1_0_Guide.pdf**.

---

## Tools

### BEAR Keynote Tools 3.0 (app, V2 template, in testing)

One app for every inspector. It replaces Keynote Tools 2.2, Kurt's version and Re-Inspection Tools 2.2; those stay as they are until 3.0 is proven. Everything is found by what it is (title text, size, style, position), never by slide number. The inspector's guide is `docs/How to use BEAR Keynote Tools.html` (it ships in the app folder).

**What ships** (`./build.sh` makes `dist/BEAR Keynote Tools/`, the folder that goes in Dropbox under *CA Completed Inspections*):
- **First launch on a Mac**: the program offers a one-time setup (also in the menu as *Set up this Mac*): a Finder alias of the app on the Desktop, the app in the Dock, the hotkeys (by default five signed Apple Shortcuts from `Hotkeys (optional)/Shortcuts`, made by `shortcuts/make_shortcuts.sh` at build time, each a Run Shell Script that loads the engine from Dropbox; setup opens them for import and explains Allow Running Scripts and the keys, which macOS won't let a program set. If Hammerspoon is installed, setup offers it instead: `~/.hammerspoon/bear_keynote.lua` becomes a stub that `dofile`s the copy in Dropbox, `require("bear_keynote")` is added to `init.lua`, Hammerspoon reloaded via `hs`), and Finder showing the tools folder for Dropbox's *Make available offline* (Dropbox ignores the system Keep Downloaded marker, so that step is by hand). It is remembered in `~/Library/Application Support/BEAR Keynote Tools/setup-done`, outside Dropbox, so program updates never undo it or ask again. Keep updates to the engine file: replacing the app changes its signature and macOS asks for permissions again.
- `BEAR Keynote Tools.app`: double-click it with the report open. A menu shows the report, its type and the tools, each labelled *Whole report* or *This page only*; a progress window and a summary follow. The summary closes itself (4 s, 12 s with notes) and the Condense heads-up starts on its own after 3 s, so nothing needs a click.
- `Program Files/BEAR Keynote Tools engine.scpt` + `Program Files/Arrows/`: the program and the arrow / Re-Inspection label images. The app only finds and runs this file, so the program can be updated without rebuilding the app (macOS keeps the app's permissions). A copy also sits inside the app in case the app is moved alone.
- `How to use BEAR Keynote Tools.html`, and `Hotkeys (optional)/` (the five Shortcuts, and `bear_keynote.lua` for Hammerspoon; ⌃⌥1–5 while Keynote is in front: 1 whole report, 2 this page, 3 this page manual order, 4 condense, 5 whole report manual order).

**Report type.** From `_bear/inspection.json` (Mode, per job-contract.md; a warning if its `schema_version` is newer than 1 or its Report File names another report). Older folders: "REINSP" in the folder name or a Re-Inspection Date on page 2 means re-inspection; "drainage only" means drainage. A re-inspection report opens with the re-inspection tools; the menu switches between the two sets.

**Standard tools**
- **Whole report – organize, standard photo order.** First the front pages. Then, on every visible "Observed Condition…" page: photos into the grid, Item Image labels made fresh and numbered by position (continuing across cont'd pages), arrows on every photo except the floor elevation map, the page's keyword label (SURFACE DRAINAGE, HORIZONTAL CRACKING, WELL WITHIN GUIDELINE…) deleted, and the body text placed below or beside the photos. Extra photos go on a cont'd page; body text that won't fit goes on a text-only cont'd page. Regional Data pages, floor plans and all other pages are left alone, and so are pages that still hold two sections (condensed). Running it twice gives the same result.
  - *Front pages:* the cover photo is replaced by its full-resolution original from inside the report, centre-cropped to 727 × 421 (this saves the report once); "Dear XX" and "built in XX" are filled from the prep file and the intro block is centred; the "XX REPORT" label is deleted and the homeowner or standard conclusion kept; the seismic page's CGS zone labels are moved just off the page.
- **Whole report – organize, keep my manual photo order** (Kurt's version): the same, but each photo snaps to its nearest free grid slot in the order placed.
- **This page only – organize, standard photo order** / **keep my manual photo order** (no new arrows): the page showing in Keynote.
- **Whole report – condense pages** (two passes, Plan 2.3): first it measures every visible Observed Condition page and works out the fewest pages the sections fit on with tight spacing (2.2's fit rule: everything ends by y 1000; a section is never split or reordered; of the layouts with that page count it takes the one whose fullest page is emptiest). Then on each page holding more than one section, the room left above y 950 is shared out between the sections, at most 60 points each (`CONDENSE_BOTTOM`, `CONDENSE_MAX_GAP`), so spacing never adds a page. Section titles kept; it works on a copy of the page and leaves the page untouched if the paste doesn't land, and stops if Keynote or this report isn't in front. Needs Accessibility permission (the app checks and explains).

**Re-inspection tools**
- **Whole report / This page only – place the new photos.** Photos from the original report (in a grid slot within 10 pt, or with their own Item Image label under them) keep their places and numbers. New photos fill the free slots (normal, landscape, wide, then map) with the next Item Image numbers and arrows. Template pages added at this visit (red title or a keyword label) are organized the standard way. Overflow makes cont'd pages.
- **This page only – snap photos to the grid**: every photo to its nearest slot; labels kept; no arrows.
- **Whole report – condense pages, add Re-Inspection labels**: Condense, then `Re-Inspection_Label.png` (80 wide at 680,7) on every visible page up to one past the last Observed Condition page.
- **Whole report – expand condensed pages**: each section after the first on a condensed page goes onto its own page (by `duplicate slide`, no clipboard), moved to the top; page 2 gets the red Re-Inspection Date / Report Date lines if missing.

**Photo sizes** are recognized with tolerance so older reports work: photo ≥ 140 × 140; wide 434 × 267 or 400–600 wide; landscape 333 × 250 or 300–400 wide and wider than tall; map 668 × 411 or any image ≥ 600 wide.

**Arrows and label images** come from `Program Files/Arrows`, else the PRIMARY starter folder's `Arrows` in Dropbox, else an `Arrows` folder next to the report.

**Without the app:** `osascript -e 'on run a' -e 'return (load script (POSIX file (item 1 of a)))'"'"'s cli_main(a)' -e 'end run' "Program Files/BEAR Keynote Tools engine.scpt" organize-all` (load it like this rather than `osascript engine.scpt …`: running the file directly makes osascript save the program's state back into it, which would re-sync the shared Dropbox copy every time) (also `fix-slide`, `fix-slide-keep`, `condense`, `front-pages` or `1`–`5`, and `organize-all-keep`; in a re-inspection report these run the re-inspection versions; and `expand`, `reinsp-organize-all`, `reinsp-organize-slide`, `reinsp-snap`, `reinsp-condense`). The slide programs take an optional slide position in the file (skipped slides counted).

### Keynote Tools (v2.2)

The primary formatting tool for new inspection reports. Presents a menu at launch with four programs:

**1: Organize All Slides (with arrows)**
Full pass over the detected slide range. Positions photos into a standardized grid, creates Item Image labels, cleans up text boxes, repositions the body text box based on the photos on the slide, and places directional arrows on every photo. If a slide has more photos than available grid slots, continuation slides are created automatically. Start and end slides are auto-detected from the 200×267px property overview photo.

**2: Fix One Slide (reset photo order, with arrows)**
Same as Program 1 but for a single slide. Photos are reassigned to grid positions sequentially and arrows are placed. Defaults to the slide currently open in Keynote.

**3: Fix One Slide (keep photo order, no arrows)**
Single-slide photo straightening that snaps each photo to its nearest grid position without reordering. No arrows placed. Adds labels for any photo missing one and creates a text-only continuation slide if the body text no longer fits. Use this after manually arranging photos when you want the grid tidied without disturbing your ordering or adding duplicate arrows.

**4: Condense Slides**
Scans the detected slide range top-to-bottom and merges any slide whose content fits onto the previous slide. Sections are spaced by `section_offset` (see v2.2 below). Useful after content editing has left slides partially filled. Keynote must stay frontmost while this runs.

---

### Kurt's Version (v2.2)

A variant of Keynote Tools for inspectors who arrange photos by hand before running the cleanup. The menu prompt reads "Select Program - Kurt's Version" so it is easy to tell apart. Uses the same Arrows folder.

**1: Organize All Slides (with arrows)**
Same as Keynote Tools Program 1, except photos are sorted by their current on-slide position (top-to-bottom, then left-to-right) and each is snapped to its nearest free grid slot, so a manual arrangement is preserved.

**2: Fix One Slide (keep photo order, no arrows)**
Same as Keynote Tools Program 3.

**3: Condense Slides**
Same as Keynote Tools Program 4.

The reset-order program (Keynote Tools Program 2) is not included.

---

### Re-Inspection Tools 2.3 (v1.3, Dec 11, 2026)

A stopgap until Keynote Tools 3.0 takes over re-inspections: 2.2 with flexibility for original reports made with older templates. Same menu and behaviour, except:
- Sizes are recognized with a tolerance and by shape, not exact numbers: a photo is any image at least 140 × 140, a wide photo is 400–600 wide, a landscape photo 300–400 wide, and a map is the 668 × 411 floor elevation map or any full-width image. The map's label goes 6 pt under the map whatever its height.
- Organize Entire Report only touches visible Observed Condition pages, so Regional Data, Underlying Geology, the floor plan and hidden template pages are never rearranged. Page titles are found by position, not as the first text near the top.
- A page keyword label is only deleted if its first line is all caps.
- Arrows and the Re-Inspection label image are found next to the report, else in the PRIMARY starter folder's Arrows in Dropbox (CA Completed Inspections), else `~/Desktop/DS - Insp - TEMPLATE/Arrows`, else next to the script (prep's re-inspection folders have no Arrows folder).

### Re-Inspection Tools (v1.2)

Handles the additional steps specific to re-inspection report preparation, where original photos are carried forward and new re-inspection photos are added. Presents a menu at launch with five programs:

**1: Expand Slides**
Splits condensed slides back apart, one observation block per slide. Run this before organizing a re-inspection report that was previously condensed. Also adds red "Re-Inspection Date:" and "Report Date:" fields (with "tbd" placeholders) to page 2.

**2: Organize Entire Report (Re-Inspection)**
Runs the re-inspection organizer across all detected content slides. Photos already at grid positions are treated as originals and left in place; new photos fill the remaining slots and get arrows and red Item Image labels. Fresh template slides (red title or bottom label) treat every photo as new.

**3: Organize Current Slide (Re-Inspection)**
Same as Program 2 but for the currently visible slide only.

**4: Snap Photos to Grid**
Snaps photos to the nearest grid position on the current slide. No reordering, no arrows. Also cleans up stray text boxes, adds missing labels, and repositions the body text.

**5: Condense Slides**
Same merge logic as Keynote Tools Program 4. Afterwards, places the Re-Inspection label image (`Arrows/Re-Inspection_Label.png`) on every visible slide in the report range. Run it once per report; each run adds another label.

---

### Report Extractor (v1.0)

A Python tool that walks a folder tree, finds every Foundation & Drainage Inspection Report Keynote file, and extracts the text content into structured plain-text `.txt` files. One file is produced per report and saved to a timestamped folder on the Desktop.

The primary use case is uploading the resulting `.txt` files into a Claude project so Bear inspectors can query past report language, for example how the team typically writes up a high water table finding or what language is used for concrete slab cracking within tolerance.

**What it extracts** from each report: the introduction text (slide 2), each observed condition block with its title and body text, and the conclusion. Slides with no body text, hidden slides, the title page, item image labels, page numbers, and appendix slides are excluded. Multi-block condensed slides are split so each condition gets its own section in the output.

**How to run it:** double-click `Extract Reports.command`, select a folder in the dialog, and let it run. The tool searches all subfolders automatically and can handle a top-level archive folder containing hundreds of jobs. When complete, Finder opens to the output folder.

**Runtime:** approximately 16 seconds per report on a MacBook Air with mixed local and cloud-synced files. 100 reports takes roughly 27 minutes; 500 takes about 2 hours.

**Required files** (all three must stay in the same folder):

- `Extract Reports.command`: the launcher
- `extract_reports.py`: main Python script
- `extract_report.applescript`: AppleScript module called once per report

**Installation note:** downloaded `.command` files lose their executable permission on macOS. Before first use, run `chmod +x ~/Desktop/Report\ Extractor/Extract\ Reports.command` in Terminal. Python 3 must also be installed.

---

## Version History

### Keynote Tools

- **v1.0**: Initial release with Programs 1, 2, and 3. Portrait and landscape photo grid layout, text box cleanup and repositioning based on photo count, and arrow placement with three arrow types selected by slide title.

- **v1.1**: Added Program 4 (Condense Slides).

- **v1.2**: Added open file detection across all four programs. Fixed dialog focus and Keynote foreground behavior.

- **v1.3**: Added rebar rusting slide detection with adjusted body text width and arrow type. Reworked Condense Slides to run top-to-bottom. Added auto-detection of start and end pages from property overview photos. Hidden slides excluded from auto-detection. Current slide used as default for Programs 2 and 3.

- **v1.4**: Initial release to Bear team. Program 2 updated to include arrow placement. All page/slide number dialogs removed in favor of auto-detected values. Fixed off-canvas image exclusion across all programs. Added page range auto-detection to Program 4.

- **v1.5**: Fixed wide photo and text box placement. When a wide photo is present, the text box is placed full-width at x=34 in the next row with additional spacing for the caption label.

- **v2.0**: Added overflow handling to Programs 1 and 2. Continuation slides are created when a slide has more photos than grid slots. Labels are created for all photos starting at Item Image 1. Body text moves to the last slide; a text-only continuation slide is created if needed. Program 3 gains label creation for photos missing a label.

- **v2.2**: Floor elevation map support. The map is now 668×411 (previously 434×267). Programs 1 to 3 place it after all other photos, at grid slot 1 or slot 4, spanning the full grid width and two rows. Its Item Image label goes at x=50, y=map top + 417, numbered in sequence with the other photos, and the body text is placed full width below it. Condense Slides now adds 10pt more space between sections (`section_offset`, previously a 10pt overlap).

### Kurt's Version

- **Initial**: Companion to Keynote Tools v2.0. Program 1 sorts photos by on-slide position and snaps each to its nearest free slot. Reset-order program removed; programs renumbered.

- **v2.2**: Same floor elevation map and Condense spacing changes as Keynote Tools v2.2. Fixed continuation slide label numbering, which assumed every slot on the previous slide was filled.

### Re-Inspection Tools

- **v1.0**: Separate tool bundle for re-inspection report preparation, including Expand Slides, re-inspection-specific organizer programs, and Re-Inspection label placement.

- **v1.2**: Floor elevation map support in Programs 2 to 4, including original maps occupying their full span. Fixed continuation slide numbering on fresh template slides, which repeated the last label number from the previous slide. Condense Slides spacing change, same as Keynote Tools v2.2.

### Report Extractor

- **v1.0**: Python tool for batch extraction of inspection report text from Keynote files. Folder tree search, multi-block slide detection, cloud file pre-open handling, and structured `.txt` output.

---

## Notes for Developers

### BEAR Keynote Tools 3.0
- Sources: `src/BEAR Keynote Tools engine.applescript` (the program) and `src/app/BEAR Keynote Tools.applescript` (the app, which only loads the engine and calls `app_main`). Run `./build.sh`; it builds `dist/BEAR Keynote Tools/` and ad-hoc signs the app.
- To update inspectors, replace `Program Files/BEAR Keynote Tools engine.scpt` in the Dropbox folder. Rebuilding the app changes its signature, so macOS asks everyone for permissions again: only replace the app when it has to change.
- The app keeps nothing in itself (no changing properties), so the copy in Dropbox never changes when someone runs it.
- Labels are made with `make new text item` and given the font, size and colour of an existing label (Helvetica Bold 12 black if the page has none), so no clipboard is needed. Cont'd pages and Expand use `duplicate slide`. Only Condense still uses copy/paste.
- Keynote won't let a script delete a slide's two built-in (empty) placeholder boxes; deletes skip anything Keynote refuses.
- When a page is split, it is duplicated before anything moves. The copy and the original keep every item in the same order, so photos are matched by their index, never by a parking position.
- Keynote's `slide number` leaves skipped slides out; the slide showing is found by matching `current slide` against each slide.

### Keynote Tools 2.2 and earlier

- All scripts run from Script Editor as plain `.applescript` files. Exporting as compiled apps introduces macOS Accessibility permission issues, especially for programs that use keyboard shortcuts.
- Programs that use clipboard keystrokes (`cmd+A`, `cmd+C`, `cmd+V`) require Keynote to remain frontmost throughout their run. This includes label creation, continuation slides, and Condense.
- `skipped of every slide of theDoc` is fetched as a single Apple Event at the start of each program to avoid per-slide round-trips.
- All coordinate values (grid positions, y thresholds, page detection bounds) are hardcoded to the Bear Engineering Keynote template dimensions. If the template changes, these values will need to be updated.
- Photo types are identified by size. The floor elevation map is detected by the `is_map_size` handler (666 to 670 wide, 409 to 413 tall). Where it can go on each grid is set by `map_valid_slots` and `map_span`, which are defined alongside each grid's coordinate lists.
- Item Image labels are created by copying an existing label on the slide, because Keynote does not allow setting font, size, or color on newly created text items. A slide needs at least one label for new ones to be made.
- Condense spacing is controlled by `section_offset` in each script's Condense program.

---

## Team

Developed by David Strout
Bear Engineering, San Francisco Bay Area
Licensed to Domalytx, Inc. under consulting agreement effective 3/20/2026