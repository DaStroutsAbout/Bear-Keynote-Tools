# Handoff from the "BEAR Workflow Improvements brainstorm" session

Imported 2026-12-10 from local_f7b06772 (transcript log
`~/.claude/projects/-Users-davidstrout/a8c1686e-….jsonl`). That session wrote Plan.md (Dec 9). On Dec 10
it took David's Keynote Tools 2.2 request (the same one in `HANDOFF-from-keynote-2.2-session.md`),
diagnosed it against real files and proposed a plan. David hasn't answered its four questions yet.

## Decisions David made there
- Goal: lowest AI cost while staying simple to use. Claude only reads documents and writes report text.
- Haluk's Developer Brief is **reference only**. Don't build from it until David vets it.
- Workflow: standalone prep the day before, then one master Keynote program (mode, auto-sort, organize,
  write-up picker, front pages, optional bear-report, condense, final checks) with hotkeys.
- First goal now: **"get to a functional version with the current features"** on the V2 template.
- Test on scratch copies only. Propose a plan before changing anything.

## How it diagnosed the problems
It copied the untouched 839 St Francis report (before), the "- 2.2 cleanup" copy (after) and the master
template, then dumped every text box, image and shape with position and size using a JXA script. Copies
of the dumps are in this session's scratchpad `brainstorm/` folder: `before.json`, `after.json`,
`template.json`, `dump.js`, `main_summary.txt`.

## What went wrong in 2.2, and why
1. **"On the page" means the top-left corner is on the page.** V2 page labels are 800 pt wide and start at
   x = −9 to −26, so 2.2 treats them as off the page and leaves them, but they still print: HORIZONTAL
   CRACKING, OPTION 1 – SHORT DISTANCES, SUBSURFACE INSPECTION, EFFLORESCENCE. The floor elevation label
   ("WELL WITHIN GUIDELINE…") sits above the 880 pt line, so 2.2 took it for the body text and moved it on
   top of the Observation Details.
2. **Page range = first to last 200 × 267 photo.** That range now includes the Horizontal Cracking and
   Groundwater regional-data pages. There 2.2 treated the 692 × 485 map as a photo: snapped it from
   (35, 75) to (50, 57), added an arrow, and moved the legend list on top of the map (the "deleted" legend).
   The "INSERT HERE" placeholder behind the map now peeks out.
3. **Seismic page with no labels.** The template's seismic pages have no Item Image labels, and 2.2 only
   makes labels by copy-pasting one already on the slide, so it made none. The same copy-paste method is
   behind the Program 3 numbering glitch. Once the body text moved up, the "Landslide" zone label landed on
   top of it.
4. **Other problems:**
   - Conclusion: "DS REPORT" still shows. The HOMEOWNER CONCLUSION label and block sit at y 900 and run
     off the bottom, so they print. This client is a homeowner, so that block may be the right one.
   - Cover: the photo is a 200 × 150 thumbnail, and the "Edit Mask -> Size: 727 x 421" note is still on the page.
   - Intro: 2.2 never touches it. "Dear XX", the year "XX" and the loose "1990" cue box remain.

## Its proposed plan (not yet approved)
1. Make **Keynote Tools 3.0 as a new file**. 2.2 stays until 3.0 is proven. Same menu. Pull the three
   near-copies of the photo-arranging code into one shared routine.
2. Find things by what they are:
   - Work on every visible "Observed Condition…" page.
   - Leave "Regional Data" and floor-plan pages alone.
   - Recognize page labels by size and style, and by overlapping the page at all; delete them wherever they sit.
   - Body text = the "Observation Details" box.
3. **Make labels from scratch** in the standard style, numbered 1…N and continuing across cont'd pages.
4. **Cover:** take the full-resolution original from inside the report, scale to 727 wide, crop to 421
   around the center with `sips`, put it in the frame, delete the instruction text.
5. **Intro:** letter 18 pt below the attachments list, description 15 pt below the letter, both centered.
   If the description would pass the page number, close the letter gap to 8 pt (bear-report's rules).
6. **Conclusion:** delete the visible "XX REPORT" label; homeowner block per question 3.
7. **Test** on fresh scratch copies of the 839 St Francis report and the template. Check automatically (no
   text over photos, no label half on the page, numbering, regional pages unchanged, cover exactly
   727 × 421, intro gaps), show before/after page images, then David runs it on a copy.

## Its open questions to David
1. Cover frame: keep the black border around the photo, or drop it?
2. Seismic zone label ("Landslide"): move it off the page beside the slide, or delete it?
3. Homeowner conclusion: swap that block in automatically for homeowners, or always move it off the page?
4. Intro: also fill "Dear XX" (first name?) and the year from the prep file, or only fix positions?
5. David's notes cut off at "And then also shift the…". What was the last thing?

### David's answers (Dec 10, given in the master Keynote program session)
1. Cover: **drop the black border**.
2. Seismic zone label: **move it off the page** beside the slide (writer still sees it, it doesn't print).
3. Homeowner conclusion: **swap it in automatically** when the client type is Homeowner.
4. Intro: **fill "Dear <first name>" and the year built** from the prep file, then fix positions.
5. Still open: the cut-off note ("And then also shift the…").

## Other facts it established
- Prep's template setting now points at "PRIMARY - MAKE A COPY DO NOT EDIT" (the Dec 9 missing-folder
  problem is fixed).
- Prep writes `_bear/inspection.json` into each inspection folder: client name, first name, client type,
  year built, reinspection flag, CGS zones. The 839 St Francis copy has one. `job-contract.md` (the agreed
  schema) does not exist yet.
- V2 template: three PIC IMPORT pages, a keyword label on each condition slide, alternative write-ups with
  short headings on 59 of the 89 condition slides; 6 cover letters and the structure paragraphs live off
  page 2.
