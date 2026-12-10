# Handoff from "Keynote tools 2.2 improvements" session

That session (local_77b222c1, worked from `~/Downloads/BEAR Prep`) ran on 2026-12-10 for about a minute
before David interrupted it. This session (the master Keynote program) replaces it. Source: its full
transcript log (`~/.claude/projects/-Users-davidstrout-Downloads-BEAR-Prep/c6638c60-….jsonl`), all 87 messages.

## What David asked for (his one request, Dec 10)
For Keynote Tools 2.2 on the new (V2) template. He asked for a plan first, tests on scratch copies, and no
changes before he OKs them.
1. **Cover photo (page 1).** On Organize All Slides, scale the cover photo up to 727 wide, then crop the
   height to 421 around the photo's center (the template's cover frame).
2. **Intro page (page 2).** The "Dear [client]" block (homeowner / buyer / seller wording and notes) and
   the house-description paragraph should always start in the same place. They shift up or down with the
   number of references listed. Use the spacing rules bear-report already has.
3. **Bottom keyword labels.** On "Floor elevation results & signs of foundation movement" he had to delete
   the page label by hand; it breaks the unused-label detection. On concrete cracking/spalling the
   "horizontal cracking" label at the bottom wasn't deleted. Page labels must be deleted properly.
4. **Horizontal Cracking Regional Data page.** The photo got shifted, an arrow was added (not wanted), and
   all the legend text was deleted (must be kept).
5. **Observed Groundwater In Crawlspaces Regional Data page.** No arrow, and the photo must stay put.
6. **Seismic detailing and risk mitigation notes page.** All Item Image labels got deleted.
7. **Conclusion page.** Delete the yellow "my write-up" label box above whichever inspector's write-up
   is visible.
8. Look for any other mistakes and report them.

Test material: `~/Desktop/DS - Insp - 839 St Francis Blvd, Daly City - due 12:17 copy for testing/`. It holds
the report before (`… Daly City.key`, 09:55) and after a Keynote Tools 2.2 run (`… - 2.2 cleanup.key`, 10:29).
Work on further copies only.

## Decisions David made
None beyond the request above. The session was interrupted before it proposed a plan.

## Files changed or created
None. It only listed folders, compared checksums, decompiled Keynote Tools into its own scratchpad and
read bear-report's scripts. The `_bear/` and `Arrows/` folders in the test folder were already there
before it started (made 11:04–11:10; the session began 11:31).

## Left half-done
Everything. It stopped while checking whether Keynote was open, before reading the two test reports.
Its four-step plan (find the code, look at the test report and template, find bear-report's intro rules,
write up a plan) got as far as step 3.

## Useful things it found (checked again here)
- bear-report's `scripts/bear.py` already has:
  - `COVER_FRAME = (727, 421)` and a JXA `REPLACE_COVER` routine that swaps the page-1 cover image.
  - The intro-page layout rules (`INTRO_LETTER_GAP` and the intro layout code), which are the spacing
    rules for item 2.
- **bear-report depends on Keynote Tools' exact source.** `scripts/build_deck_tools.py` builds
  `~/Applications/BEAR Deck Tools.app` from `~/Desktop/Keynote Tools 2.2.scpt` by pattern-matching its menu,
  its "Use this file?" dialog and Program 3. If those patterns change, it stops with "Nothing built".
  Any change to the menu or Program 3 here has to be coordinated with the bear-report session. An
  `on run argv` entry point could replace that patching entirely.
- That builder's background Program 3 makes missing labels with `make new text item` and copies an
  existing label's font, size and color. The README says that isn't possible, so it's worth testing as
  the fix for the Program 3 label glitch (no clipboard, no keystrokes).
