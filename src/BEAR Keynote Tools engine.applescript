-- ============================================================
-- BEAR KEYNOTE TOOLS 3.0  (engine)  (BEAR Engineering, V2 report template)
-- ============================================================
-- One program for every inspector: replaces Keynote Tools 2.2, Kurt's
-- version and Re-Inspection Tools 2.2. The BEAR Keynote Tools app loads
-- this file and calls app_main; hotkeys run it with osascript. Everything
-- is found by what it is (title text, size, style, position), never by
-- slide number.
--
--  * Standard tools: Organize all pages (photos in the grid, Item Image
--    labels made fresh, arrows, keyword labels deleted, body text placed,
--    cont'd pages; also the front pages), either putting the photos in
--    order or keeping the order they were placed in (Kurt's way),
--    Organize this page (the same two ways), Condense.
--  * Re-inspection tools: originals keep their places and numbers, new
--    photos get the free slots, the next numbers and arrows; Snap to
--    grid; Condense with Re-Inspection labels; Expand condensed pages.
--  * The mode comes from the job file prep writes (_bear/inspection.json,
--    job-contract.md), else the folder name, else page 2.
--  * Photos, wide photos, landscape photos and maps are recognized by
--    size with tolerance (older reports used other sizes).
--  * Without the app (hotkeys):
--      osascript -e 'on run a' -e 'return (load script (POSIX file
--        (item 1 of a)))'"'"'s cli_main(rest of a)' -e 'end run' <this file> organize-all
--    (load it, don't run the file: osascript would save state into it)
--    Programs: organize-all, fix-slide, fix-slide-keep, condense,
--    front-pages (or 1-5), organize-all-keep; in a re-inspection report
--    these do the re-inspection versions. Also: expand,
--    reinsp-organize-all, reinsp-organize-slide, reinsp-snap, reinsp-condense.
--    fix-slide and the slide programs take an optional slide position in
--    the file, skipped slides included (default: the slide showing).
-- ============================================================

property SLIDE_W : 768
property SLIDE_H : 1024
property COVER_W : 727
property COVER_H : 421
property INTRO_LETTER_GAP : 18
property INTRO_DESC_GAP : 15
property INTRO_MIN_GAP : 8
property INTRO_BOTTOM : 980
property INTRO_DESC_MAX : 995
-- Condense: a section moves onto the page before if everything still ends
-- by CONDENSE_FIT (2.2's rule); room left above CONDENSE_BOTTOM (where the
-- photo grid ends) is shared out between the sections, at most
-- CONDENSE_MAX_GAP points each
property CONDENSE_FIT : 1000
property CONDENSE_BOTTOM : 950
property CONDENSE_MAX_GAP : 60
-- a cont'd page of the same section joins at the photo grid's own spacing
-- (label bottom 350 to the next row at 357)
property SAME_SECTION_GAP : 7

property program_keys : {"organize-all", "fix-slide", "fix-slide-keep", "condense", "front-pages", "expand", "reinsp-organize-all", "reinsp-organize-slide", "reinsp-snap", "reinsp-condense", "organize-all-keep"}

property label_style : missing value
property arrow_dir : ""
property run_notes : {}
property from_menu : true
property report_folder : ""
property arg_slide : 0
property engine_dir : ""

-- =====================================================
-- ENTRY POINT
-- =====================================================
-- The work is in a handler of its own: osascript saves a script's run
-- handler state back into the file, and this file is shared in Dropbox.
on run argv
	return my cli_main(argv)
end run

on cli_main(argv)
	set arg1 to ""
	try
		if class of argv is list then
			if (count of argv) > 0 then set arg1 to (item 1 of argv) as text
			-- loaded by a hotkey: the first argument may be this program's own
			-- path, which says where its Arrows folder is
			if arg1 ends with ".scpt" then
				set engine_dir to do shell script "dirname " & quoted form of arg1
				set argv to rest of argv
				set arg1 to ""
				if (count of argv) > 0 then set arg1 to (item 1 of argv) as text
			end if
		end if
	end try
	-- no argument (double-clicked in Script Editor): the app's menu
	if arg1 is "" then
		my app_main("")
		return
	end if
	my reset_state()
	set from_menu to false
	try
		if (count of argv) > 1 then set arg_slide to (item 2 of argv) as integer
	end try
	set prog_key to ""
	repeat with k from 1 to count of program_keys
		if arg1 is (item k of program_keys) or arg1 is (k as text) then set prog_key to item k of program_keys
	end repeat
	if prog_key is "" then error "BEAR Keynote Tools: unknown program \"" & arg1 & "\"."
	set theDoc to my get_document()
	set report_folder to my folder_of(theDoc)
	-- in a re-inspection report the standard keys do the re-inspection versions
	if (mode of (my detect_mode(theDoc))) is "reinspection" then
		if prog_key is "organize-all" or prog_key is "organize-all-keep" then set prog_key to "reinsp-organize-all"
		if prog_key is "fix-slide" then set prog_key to "reinsp-organize-slide"
		if prog_key is "fix-slide-keep" then set prog_key to "reinsp-snap"
		if prog_key is "condense" then set prog_key to "reinsp-condense"
	end if
	set summary to ""
	if prog_key is "organize-all" then
		set summary to my program_organize_all(theDoc, false)
	else if prog_key is "organize-all-keep" then
		set summary to my program_organize_all(theDoc, true)
	else if prog_key is "fix-slide" then
		set summary to my program_fix_slide(theDoc, false, true)
	else if prog_key is "fix-slide-keep" then
		set summary to my program_fix_slide(theDoc, true, false)
	else if prog_key is "condense" then
		set summary to my program_condense(theDoc)
	else if prog_key is "front-pages" then
		my front_pages(theDoc)
		set summary to "Front pages done."
	else if prog_key is "expand" then
		set summary to my program_expand(theDoc)
	else if prog_key is "reinsp-organize-all" then
		set summary to my program_reinsp_all(theDoc)
	else if prog_key is "reinsp-organize-slide" then
		set summary to my program_reinsp_slide(theDoc, "new")
	else if prog_key is "reinsp-snap" then
		set summary to my program_reinsp_slide(theDoc, "snap")
	else if prog_key is "reinsp-condense" then
		set summary to my program_reinsp_condense(theDoc)
	end if
	return my finish(summary)
end cli_main

on finish(summary)
	set msg to summary
	if (count of run_notes) > 0 then
		set msg to msg & return & return & "Notes:"
		repeat with n in run_notes
			set msg to msg & return & "- " & (contents of n)
		end repeat
	end if
	if from_menu then
		activate
		if msg does not contain "nothing was changed" then set msg to msg & return & return & "Cmd-Z in Keynote undoes it if something isn't right."
		-- closes by itself: a few seconds, longer when there are notes to read
		set secs to 4
		if (count of run_notes) > 0 then set secs to 12
		display dialog msg buttons {"OK"} default button "OK" with title "BEAR Keynote Tools 3.0" giving up after secs
	else
		display notification summary with title "BEAR Keynote Tools"
		return msg
	end if
end finish

on add_note(t)
	set end of run_notes to t
end add_note

on get_document()
	tell application "Keynote"
		if (count of documents) is 0 then error "No Keynote report is open."
		return front document
	end tell
end get_document

on folder_of(theDoc)
	try
		tell application "Keynote" to set f to file of theDoc
		set p to POSIX path of (f as alias)
		if p ends with "/" then set p to text 1 thru -2 of p
		return do shell script "dirname " & quoted form of p
	on error
		return ""
	end try
end folder_of

-- =====================================================
-- SMALL HELPERS
-- =====================================================
on overlaps_page(x, y, w, h)
	return (x < SLIDE_W and (x + w) > 0 and y < SLIDE_H and (y + h) > 0)
end overlaps_page

on center_on_page(x, y, w, h)
	set cx to x + w / 2
	set cy to y + h / 2
	return (cx >= 0 and cx <= SLIDE_W and cy >= 0 and cy <= SLIDE_H)
end center_on_page

on near(a, b, tol)
	return ((a - b) <= tol and (b - a) <= tol)
end near

on has_lowercase(t)
	considering case
		repeat with c in (characters of t)
			if "abcdefghijklmnopqrstuvwxyz" contains (contents of c) then return true
		end repeat
	end considering
	return false
end has_lowercase

on has_capital(t)
	considering case
		repeat with c in (characters of t)
			if "ABCDEFGHIJKLMNOPQRSTUVWXYZ" contains (contents of c) then return true
		end repeat
	end considering
	return false
end has_capital

on trim(t)
	set t to t as text
	set ws to {" ", tab, return, linefeed, character id 8232, character id 8233}
	repeat while (length of t) > 0 and ws contains (character 1 of t)
		if (length of t) is 1 then return ""
		set t to text 2 thru -1 of t
	end repeat
	repeat while (length of t) > 0 and ws contains (character -1 of t)
		if (length of t) is 1 then return ""
		set t to text 1 thru -2 of t
	end repeat
	return t
end trim

on contd_suffix()
	return " (cont" & (character id 8217) & "d)"
end contd_suffix

on strip_contd(t)
	set t to my trim(t)
	set sufs to {my contd_suffix(), " (cont'd)", "(cont" & (character id 8217) & "d)", "(cont'd)"}
	repeat
		set changed to false
		repeat with s in sufs
			set s to contents of s
			set n to length of s
			if (length of t) > n then
				if (text (-n) thru -1 of t) is s then
					set t to my trim(text 1 thru (-n - 1) of t)
					set changed to true
				end if
			end if
		end repeat
		if not changed then exit repeat
	end repeat
	return t
end strip_contd

on is_contd(t)
	return (my strip_contd(t)) is not (my trim(t))
end is_contd

on sort_by_key(lst)
	-- insertion sort on records that have a "key" field
	set out to {}
	repeat with r in lst
		set r to contents of r
		set placed to false
		repeat with k from 1 to count of out
			if (key of r) < (key of (item k of out)) then
				if k is 1 then
					set out to {r} & out
				else
					set out to (items 1 thru (k - 1) of out) & {r} & (items k thru -1 of out)
				end if
				set placed to true
				exit repeat
			end if
		end repeat
		if not placed then set end of out to r
	end repeat
	return out
end sort_by_key

on shell_ok(cmd)
	try
		do shell script cmd
		return true
	on error
		return false
	end try
end shell_ok

on file_exists(p)
	return my shell_ok("test -f " & quoted form of p)
end file_exists

-- a file, a folder or an app
on path_exists(p)
	return my shell_ok("test -e " & quoted form of p)
end path_exists

-- The job file prep writes into the inspection folder
-- (_bear/inspection.json; fields in job-contract.md). "" if missing.
on job_value(k)
	if report_folder is "" then return ""
	set f to report_folder & "/_bear/inspection.json"
	if not my file_exists(f) then return ""
	try
		return my trim(do shell script "plutil -extract " & quoted form of k & " raw -o - " & quoted form of f)
	on error
		return ""
	end try
end job_value

-- =====================================================
-- READING A SLIDE
-- =====================================================
-- Returns {tlist:{...}, ilist:{...}} with one record per item:
--   tlist: {idx, x, y, w, h, txt}
--   ilist:  {idx, x, y, w, h, fname, typ}  typ: photo/land/wide/map/arrow/other
on read_slide(theDoc, i)
	set tlist to {}
	set ilist to {}
	tell application "Keynote"
		tell slide i of theDoc
			set nt to count of text items
			if nt > 0 then
				set tps to position of every text item
				set tws to width of every text item
				set ths to height of every text item
				set txs to object text of every text item
			end if
			set ni to count of images
			if ni > 0 then
				set ips to position of every image
				set iws to width of every image
				set ihs to height of every image
				set ifs to {}
				try
					set ifs to file name of every image
				end try
			end if
		end tell
	end tell
	repeat with k from 1 to nt
		set p to item k of tps
		set t to ""
		try
			set t to (item k of txs) as text
		end try
		set end of tlist to {idx:k, x:(item 1 of p), y:(item 2 of p), w:(item k of tws), h:(item k of ths), txt:t}
	end repeat
	repeat with k from 1 to ni
		set p to item k of ips
		set fn to ""
		try
			set fn to (item k of ifs) as text
		end try
		set w to item k of iws
		set h to item k of ihs
		set end of ilist to {idx:k, x:(item 1 of p), y:(item 2 of p), w:w, h:h, fname:fn, typ:my image_type(w, h, fn)}
	end repeat
	return {tlist:tlist, ilist:ilist}
end read_slide

-- Floor elevation map: 668 x 411 (per Nate), or any full-width image
-- (older reports used other map sizes).
on is_map_size(w, h)
	if w >= 664 and w <= 672 and h >= 407 and h <= 415 then return true
	return (w >= 600 and h >= 140)
end is_map_size

-- Sizes with tolerance, so reports made with older templates work too:
-- photo = at least 140 x 140; wide = 400-600 wide (two columns);
-- landscape = 333 x 250 or 300-400 wide and wider than tall; map = above.
on image_type(w, h, fn)
	if fn contains "arrow" and w <= 150 and h <= 150 then return "arrow"
	if fn contains "Re-Inspection_Label" then return "other"
	if w < 140 or h < 140 then return "other"
	if my is_map_size(w, h) then return "map"
	if (my near(w, 434, 4) and my near(h, 267, 4)) or (my near(w, 267, 4) and my near(h, 434, 4)) then return "wide"
	if w >= 400 and w < 600 and h <= 330 then return "wide"
	if (my near(w, 333, 4) and my near(h, 250, 4)) or (my near(w, 250, 4) and my near(h, 333, 4)) then return "land"
	if w > h and w >= 300 and w < 400 then return "land"
	return "photo"
end image_type

on is_photo_type(t)
	return (t is "photo" or t is "land" or t is "wide" or t is "map")
end is_photo_type

-- The title: the longest text near the top edge.
on find_title(tlist)
	set best to missing value
	repeat with r in tlist
		set r to contents of r
		if (y of r) > -15 and (y of r) < 50 and (x of r) >= -5 and (x of r) <= 765 then
			if (length of (txt of r)) > 0 then
				if best is missing value then
					set best to r
				else if (length of (txt of r)) > (length of (txt of best)) then
					set best to r
				end if
			end if
		end if
	end repeat
	return best
end find_title

on is_page_number(r)
	return ((x of r) > 700 and (y of r) > 950 and (w of r) < 60)
end is_page_number

on is_item_label(r)
	set t to my trim(txt of r)
	return (t starts with "Item Image" and (length of t) < 50)
end is_item_label

-- Page label: the large all-caps keyword label at the bottom of a
-- template page ("SURFACE DRAINAGE", "HORIZONTAL CRACKING", "WELL WITHIN
-- GUIDELINE ..."). Recognised by size, style and position, wherever its
-- corner sits: V2 labels are up to 800 pt wide and start left of the page.
on is_page_label(r)
	if (w of r) < 500 then return false
	if (y of r) < 800 then return false
	if not my overlaps_page(x of r, y of r, w of r, h of r) then return false
	set t to my trim(txt of r)
	if t is "" then return false
	if t starts with "Item Image" or t starts with "Observation Details" then return false
	if (h of r) > 200 then return false
	-- judge by the first line: some labels end with a lowercase note
	-- ("(Note: Change note about how it compares ...)")
	set first_line to my trim(paragraph 1 of t)
	if not my has_capital(first_line) then return false
	return not my has_lowercase(first_line)
end is_page_label

on find_body(tlist)
	set best to missing value
	repeat with r in tlist
		set r to contents of r
		if (txt of r) contains "Observation Details" and my overlaps_page(x of r, y of r, w of r, h of r) then
			if best is missing value then
				set best to r
			else if (length of (txt of r)) > (length of (txt of best)) then
				set best to r
			end if
		end if
	end repeat
	if best is not missing value then return best
	repeat with r in tlist
		set r to contents of r
		if (length of (txt of r)) > 100 and (y of r) >= 50 and my overlaps_page(x of r, y of r, w of r, h of r) and not my is_page_label(r) then
			if best is missing value then
				set best to r
			else if (length of (txt of r)) > (length of (txt of best)) then
				set best to r
			end if
		end if
	end repeat
	return best
end find_body

on slide_title_text(theDoc, i)
	set S to my read_slide_texts(theDoc, i)
	set t to my find_title(S)
	if t is missing value then return ""
	return my trim(txt of t)
end slide_title_text

on read_slide_texts(theDoc, i)
	set tlist to {}
	tell application "Keynote"
		tell slide i of theDoc
			set nt to count of text items
			if nt is 0 then return {}
			set tps to position of every text item
			set tws to width of every text item
			set ths to height of every text item
			set txs to object text of every text item
		end tell
	end tell
	repeat with k from 1 to nt
		set p to item k of tps
		set t to ""
		try
			set t to (item k of txs) as text
		end try
		set end of tlist to {idx:k, x:(item 1 of p), y:(item 2 of p), w:(item k of tws), h:(item k of ths), txt:t}
	end repeat
	return tlist
end read_slide_texts

on is_condition_title(t)
	return (t starts with "Observed Condition" and t does not contain "Regional Data")
end is_condition_title

on is_condition_slide(theDoc, i)
	tell application "Keynote" to set sk to skipped of slide i of theDoc
	if sk then return false
	return my is_condition_title(my slide_title_text(theDoc, i))
end is_condition_slide

-- Highest "Item Image N" on a slide (0 if none)
on max_label_number(theDoc, i)
	set m to 0
	repeat with r in my read_slide_texts(theDoc, i)
		set r to contents of r
		if my is_item_label(r) and my overlaps_page(x of r, y of r, w of r, h of r) then
			set t to my trim(txt of r)
			try
				set n to (text 11 thru -1 of t) as integer
				if n > m then set m to n
			end try
		end if
	end repeat
	return m
end max_label_number

-- Label numbers continue from the page before when this is a cont'd page
-- of the same section.
on start_number(theDoc, i)
	set t to my slide_title_text(theDoc, i)
	if not my is_contd(t) then return 1
	set base_t to my strip_contd(t)
	set j to i - 1
	repeat while j >= 1
		tell application "Keynote" to set sk to skipped of slide j of theDoc
		if not sk then
			if (my strip_contd(my slide_title_text(theDoc, j))) is base_t then
				return (my max_label_number(theDoc, j)) + 1
			end if
			return 1
		end if
		set j to j - 1
	end repeat
	return 1
end start_number

-- =====================================================
-- GRID
-- =====================================================
on grid_for(is_land)
	if is_land then
		return {slots:{{41, 73}, {394, 73}, {41, 373}, {394, 373}, {41, 673}, {394, 673}}, labels:{{40, 330}, {390, 330}, {40, 630}, {390, 630}, {40, 930}, {390, 930}}, map_valid:{1, 3}, map_span:4, wide_valid:{1, 3, 5}, cols:2}
	else
		return {slots:{{50, 57}, {284, 57}, {518, 57}, {50, 357}, {284, 357}, {518, 357}, {50, 657}, {284, 657}, {518, 657}}, labels:{{50, 330}, {284, 330}, {518, 330}, {50, 630}, {284, 630}, {518, 630}, {50, 930}, {284, 930}, {518, 930}}, map_valid:{1, 4}, map_span:6, wide_valid:{1, 2, 4, 5, 7, 8}, cols:3}
	end if
end grid_for

on span_of(t, G)
	if t is "map" then return map_span of G
	if t is "wide" then return 2
	return 1
end span_of

on valid_slots(t, G)
	if t is "map" then return map_valid of G
	if t is "wide" then return wide_valid of G
	set out to {}
	repeat with k from 1 to count of (slots of G)
		set end of out to k
	end repeat
	return out
end valid_slots

-- Reset order (Program 1 and 2): normal photos first, then wide, then the
-- floor elevation map, each taking the next free slot it is allowed in.
on assign_reset(photos, G)
	set ordered to {}
	repeat with want in {"photo", "land", "wide", "map"}
		repeat with p in photos
			set p to contents of p
			if (typ of p) is (contents of want) then set end of ordered to p
		end repeat
	end repeat
	set maxs to count of (slots of G)
	set placed to {}
	set extra to {}
	set cur to 1
	repeat with p in ordered
		set p to contents of p
		set vs to my valid_slots(typ of p, G)
		set found to 0
		repeat while cur <= maxs
			if vs contains cur then
				set found to cur
				exit repeat
			end if
			set cur to cur + 1
		end repeat
		if found > 0 then
			set end of placed to {ph:p, slot:found}
			set cur to found + (my span_of(typ of p, G))
		else
			set end of extra to p
		end if
	end repeat
	return {placed:placed, extra:extra}
end assign_reset

-- Keep order (Program 3): reading order, each photo to the nearest free
-- slot it is allowed in, so a hand arrangement (gaps included) is kept.
on assign_keep(photos, G)
	set keyed to {}
	repeat with p in photos
		set p to contents of p
		set cy to (y of p) + (h of p) / 2
		set band to (cy div 300)
		set end of keyed to {key:(band * 10000 + (x of p)), ph:p}
	end repeat
	set ordered to my sort_by_key(keyed)
	set maxs to count of (slots of G)
	set occ to {}
	repeat maxs times
		set end of occ to false
	end repeat
	set placed to {}
	set extra to {}
	repeat with e in ordered
		set p to ph of e
		set sp to my span_of(typ of p, G)
		set best to 0
		set best_d to 999999999
		repeat with s in my valid_slots(typ of p, G)
			set s to contents of s
			set free to true
			repeat with q from s to (s + sp - 1)
				if q > maxs then
					set free to false
				else if item q of occ then
					set free to false
				end if
			end repeat
			if free then
				set c to item s of (slots of G)
				set dx to (x of p) - (item 1 of c)
				set dy to (y of p) - (item 2 of c)
				set d to dx * dx + dy * dy
				if d < best_d then
					set best_d to d
					set best to s
				end if
			end if
		end repeat
		if best > 0 then
			repeat with q from best to (best + sp - 1)
				set item q of occ to true
			end repeat
			set end of placed to {ph:p, slot:best}
		else
			set end of extra to p
		end if
	end repeat
	-- placed in slot order
	set keyed to {}
	repeat with e in placed
		set end of keyed to {key:(slot of e), ph:(ph of e), slot:(slot of e)}
	end repeat
	set sorted to my sort_by_key(keyed)
	set placed to {}
	repeat with e in sorted
		set end of placed to {ph:(ph of e), slot:(slot of e)}
	end repeat
	return {placed:placed, extra:extra}
end assign_keep

on label_xy(e, G)
	set c to item (slot of e) of (slots of G)
	if (typ of (ph of e)) is "map" then
		set lx to item 1 of (item 1 of (labels of G))
		return {lx, (item 2 of c) + 417}
	end if
	return item (slot of e) of (labels of G)
end label_xy

-- =====================================================
-- LABELS AND ARROWS
-- =====================================================
on capture_label_style(theDoc, i, k)
	try
		tell application "Keynote"
			tell text item k of slide i of theDoc
				set n to count of characters of object text
				set f1 to font of character 1 of object text
				set f2 to font of character n of object text
				set z to size of character 1 of object text
				set c to color of character 1 of object text
			end tell
		end tell
		set label_style to {f1, f2, z, c}
	end try
end capture_label_style

on make_label(theDoc, i, label_text, lx, ly)
	set lsty to label_style
	if lsty is missing value then set lsty to {"Helvetica-Bold", "Helvetica-Bold", 12, {0, 0, 0}}
	tell application "Keynote"
		tell slide i of theDoc
			set nl to make new text item with properties {object text:label_text}
			set n to count of characters of object text of nl
			set font of object text of nl to item 1 of lsty
			set size of object text of nl to item 3 of lsty
			set color of object text of nl to item 4 of lsty
			if n > 11 and (item 2 of lsty) is not (item 1 of lsty) then set font of characters 12 thru n of object text of nl to item 2 of lsty
			set position of nl to {lx, ly}
		end tell
	end tell
end make_label

on init_arrows(theDoc)
	set arrow_dir to ""
	set f to my find_asset("red_arrow_horiz.png")
	if f is not "" then
		set arrow_dir to do shell script "dirname " & quoted form of f
	else
		my add_note("No Arrows folder found (with the program, in the PRIMARY starter folder or next to the report), so no arrows were placed.")
	end if
end init_arrows

on arrow_file_for(title_text)
	if arrow_dir is "" then return ""
	if title_text contains "Drainage Improvements - Exterior grade/slope" then return arrow_dir & "/blue_arrow_horiz.png"
	if title_text contains "Concrete cracking/spalling from steel rebar rusting" then return arrow_dir & "/red_arrow_vert.png"
	return arrow_dir & "/red_arrow_horiz.png"
end arrow_file_for

on body_width_for(title_text)
	if title_text contains "Concrete cracking/spalling from steel rebar rusting" then return 535
	return 700
end body_width_for

on add_arrow(theDoc, i, afile, px, py, pw, ph)
	set cx to px + pw / 2
	set cy to py + ph / 2
	tell application "Keynote"
		tell slide i of theDoc
			set na to make new image with properties {file:(POSIX file afile)}
			set aw to width of na
			set ah to height of na
			if afile ends with "red_arrow_vert.png" then
				set position of na to {cx - aw / 2, cy - ah}
			else
				set position of na to {cx - aw, cy - ah / 2}
			end if
		end tell
	end tell
end add_arrow

-- =====================================================
-- ORGANIZE ONE PAGE (shared by Programs 1, 2 and 3)
-- =====================================================
-- keep_order: Program 3 (snap to nearest slot, keep arrows as they are)
-- with_arrows: Programs 1 and 2 (old arrows removed, new ones placed)
-- start_num: first Item Image number on this page
-- Returns the number of pages added after this one (cont'd pages).
on organize_slide(theDoc, i, keep_order, with_arrows, start_num)
	set S to my read_slide(theDoc, i)
	set tlist to tlist of S
	set ilist to ilist of S
	set title_rec to my find_title(tlist)
	set title_text to ""
	if title_rec is not missing value then set title_text to my trim(txt of title_rec)
	set bw to my body_width_for(title_text)
	set base_title to my strip_contd(title_text)

	-- photos on the page (centre on the page; photos parked off the page are ignored)
	set photos to {}
	set is_land to false
	repeat with r in ilist
		set r to contents of r
		if my is_photo_type(typ of r) and my center_on_page(x of r, y of r, w of r, h of r) then
			set end of photos to r
			if (typ of r) is "land" then set is_land to true
		end if
	end repeat
	set G to my grid_for(is_land)
	if keep_order then
		set A to my assign_keep(photos, G)
	else
		set A to my assign_reset(photos, G)
	end if
	set placed to placed of A
	set extra to extra of A

	-- 0. more photos than slots: split the page first, before anything moves.
	-- A duplicate keeps every item in the same order, so the copy's photos have
	-- the same numbers as the original's: the copy loses the placed photos,
	-- the original loses the extra ones (and its body text, which moves on).
	if (count of extra) > 0 then
		if (count of photos) > 90 then error "more than 90 photos on one page."
		set pidx to {}
		repeat with e in placed
			set end of pidx to idx of (ph of e)
		end repeat
		set eidx to {}
		repeat with p in extra
			set end of eidx to idx of (contents of p)
		end repeat
		tell application "Keynote" to duplicate slide i of theDoc to after slide i of theDoc
		my delete_items(theDoc, i + 1, "image", pidx)
		my delete_items(theDoc, i, "image", eidx)
		set b to my find_body(my read_slide_texts(theDoc, i))
		if b is not missing value then my delete_items(theDoc, i, "text item", {idx of b})
		my clean_copy(theDoc, i + 1, true, true, base_title & my contd_suffix())
		-- never loop: the original must now hold only the photos that fit
		set n_left to 0
		repeat with r in (ilist of (my read_slide(theDoc, i)))
			set r to contents of r
			if my is_photo_type(typ of r) and my center_on_page(x of r, y of r, w of r, h of r) then set n_left to n_left + 1
		end repeat
		if n_left > (count of placed) then error "couldn't split the page (" & n_left & " photos still on it). Undo with Cmd-Z."
		-- lay out this page (now within the grid), then the cont'd page
		my organize_slide(theDoc, i, keep_order, with_arrows, start_num)
		set added to my organize_slide(theDoc, i + 1, keep_order, with_arrows, start_num + (count of placed))
		return 1 + added
	end if

	-- 1. photos to their slots
	tell application "Keynote"
		tell slide i of theDoc
			repeat with e in placed
				set position of image (idx of (ph of e)) to (item (slot of e) of (slots of G))
			end repeat
		end tell
	end tell

	-- 2. old arrows (only when new ones are placed)
	if with_arrows then
		set dels to {}
		repeat with r in ilist
			set r to contents of r
			if (typ of r) is "arrow" and my overlaps_page(x of r, y of r, w of r, h of r) then set end of dels to (idx of r)
		end repeat
		my delete_items(theDoc, i, "image", dels)
	end if

	-- 3. labels and page labels go; seismic zone labels move off the page
	set body_rec to my find_body(tlist)
	set dels to {}
	set park_y to 60
	repeat with r in tlist
		set r to contents of r
		if my is_item_label(r) then
			if label_style is missing value then my capture_label_style(theDoc, i, idx of r)
			if my overlaps_page(x of r, y of r, w of r, h of r) then set end of dels to (idx of r)
		else if my is_page_label(r) then
			set end of dels to (idx of r)
		else if title_text contains "Seismic detailing" then
			if my is_zone_label(r, title_rec, body_rec) then
				tell application "Keynote" to set position of text item (idx of r) of slide i of theDoc to {SLIDE_W + 20, park_y}
				set park_y to park_y + (h of r) + 10
			end if
		end if
	end repeat
	my delete_items(theDoc, i, "text item", dels)

	-- 4. new labels, numbered by position
	set n to start_num
	repeat with e in placed
		set lxy to my label_xy(contents of e, G)
		my make_label(theDoc, i, "Item Image " & n, item 1 of lxy, item 2 of lxy)
		set n to n + 1
	end repeat

	-- 5. arrows on every placed photo except the floor elevation map
	if with_arrows then
		set afile to my arrow_file_for(title_text)
		if afile is not "" then
			repeat with e in placed
				set p to ph of e
				if (typ of p) is not "map" then
					set c to item (slot of e) of (slots of G)
					my add_arrow(theDoc, i, afile, item 1 of c, item 2 of c, w of p, h of p)
				end if
			end repeat
		end if
	end if

	-- 6. body text under / beside the photos, or on a text-only cont'd page
	if body_rec is missing value then return 0
	set fits to my place_body(theDoc, i, placed, G, bw)
	if fits then return 0
	tell application "Keynote" to duplicate slide i of theDoc to after slide i of theDoc
	set b to my find_body(my read_slide_texts(theDoc, i))
	if b is not missing value then my delete_items(theDoc, i, "text item", {idx of b})
	my clean_copy(theDoc, i + 1, false, true, base_title & my contd_suffix())
	my place_body_top(theDoc, i + 1, bw)
	return 1
end organize_slide

-- CGS zone labels on the seismic page ("Landslide", "Liquefaction" ...):
-- short text on the page that is none of the page's own parts.
on is_zone_label(r, title_rec, body_rec)
	if title_rec is not missing value then
		if (idx of r) is (idx of title_rec) then return false
	end if
	if body_rec is not missing value then
		if (idx of r) is (idx of body_rec) then return false
	end if
	if my is_page_number(r) then return false
	if not my overlaps_page(x of r, y of r, w of r, h of r) then return false
	set t to my trim(txt of r)
	if t is "" or (length of t) > 60 then return false
	return true
end is_zone_label

on delete_items(theDoc, i, cls, idxs)
	if (count of idxs) is 0 then return
	-- highest index first so the others keep their numbers
	set keyed to {}
	repeat with k in idxs
		set end of keyed to {key:(0 - (contents of k)), v:(contents of k)}
	end repeat
	set sorted to my sort_by_key(keyed)
	tell application "Keynote"
		tell slide i of theDoc
			-- Keynote won't delete a slide's built-in (empty) placeholders;
			-- skip anything it refuses and carry on with the rest.
			repeat with e in sorted
				try
					if cls is "image" then
						delete image (v of e)
					else if cls is "text item" then
						delete text item (v of e)
					else if cls is "shape" then
						delete shape (v of e)
					end if
				end try
			end repeat
		end tell
	end tell
end delete_items

-- The copy keeps only: title (renamed cont'd), page number, body text,
-- and (keep_photos) the photos on the page. Everything else is deleted,
-- including off-page template text, so nothing is doubled.
on clean_copy(theDoc, i, keep_photos, keep_body, new_title)
	set S to my read_slide(theDoc, i)
	set title_rec to my find_title(tlist of S)
	set body_rec to missing value
	if keep_body then set body_rec to my find_body(tlist of S)
	-- rename the title first: deleting items renumbers the rest
	if title_rec is not missing value then
		tell application "Keynote" to set object text of text item (idx of title_rec) of slide i of theDoc to new_title
	end if
	set tdels to {}
	repeat with r in (tlist of S)
		set r to contents of r
		set keep to my is_page_number(r)
		if title_rec is not missing value then
			if (idx of r) is (idx of title_rec) then set keep to true
		end if
		if body_rec is not missing value then
			if (idx of r) is (idx of body_rec) then set keep to true
		end if
		if not keep then set end of tdels to (idx of r)
	end repeat
	set idels to {}
	repeat with r in (ilist of S)
		set r to contents of r
		set keep to false
		if keep_photos and my is_photo_type(typ of r) and my center_on_page(x of r, y of r, w of r, h of r) then set keep to true
		if not keep then set end of idels to (idx of r)
	end repeat
	my delete_items(theDoc, i, "text item", tdels)
	my delete_items(theDoc, i, "image", idels)
	-- shapes, groups, lines, tables: all go except the page number corner
	tell application "Keynote"
		tell slide i of theDoc
			repeat with cls in {"shape", "group", "line", "table", "chart", "movie"}
				set cls to contents of cls
				try
					if cls is "shape" then
						set ps to position of every shape
						repeat with k from (count of ps) to 1 by -1
							set p to item k of ps
							if not ((item 1 of p) > 700 and (item 2 of p) > 950) then
								try
									delete shape k
								end try
							end if
						end repeat
					else if cls is "group" then
						repeat with k from (count of groups) to 1 by -1
							delete group k
						end repeat
					else if cls is "line" then
						repeat with k from (count of lines) to 1 by -1
							delete line k
						end repeat
					else if cls is "table" then
						repeat with k from (count of tables) to 1 by -1
							delete table k
						end repeat
					else if cls is "chart" then
						repeat with k from (count of charts) to 1 by -1
							delete chart k
						end repeat
					else if cls is "movie" then
						repeat with k from (count of movies) to 1 by -1
							delete movie k
						end repeat
					end if
				end try
			end repeat
		end tell
	end tell
end clean_copy

-- Body text placement (2.2's rules for the portrait grid; the landscape
-- grid gets its own two-column version). Returns false when the text would
-- run past the bottom of the page.
on place_body(theDoc, i, placed, G, bw)
	set S to my read_slide(theDoc, i)
	set b to my find_body(tlist of S)
	if b is missing value then return true
	set nchars to length of (txt of b)
	-- which grid cells are used, and the lowest row that has a photo
	set cols to cols of G
	set used to {}
	set map_y to 0
	set wide_in_last to false
	set last_row to 0
	repeat with e in placed
		set p to ph of e
		set sp to my span_of(typ of p, G)
		repeat with q from (slot of e) to ((slot of e) + sp - 1)
			set end of used to q
		end repeat
		if (typ of p) is "map" then set map_y to (item 2 of (item (slot of e) of (slots of G))) + (h of p) + 53
		set r_end to (((slot of e) + sp - 2) div cols) + 1
		if r_end > last_row then set last_row to r_end
	end repeat
	repeat with e in placed
		if (typ of (ph of e)) is "wide" and (((slot of e) - 1) div cols) + 1 is last_row then set wide_in_last to true
	end repeat
	-- last used column in the lowest row
	set last_col to 0
	repeat with q in used
		set q to contents of q
		if ((q - 1) div cols) + 1 is last_row then
			set c to ((q - 1) mod cols) + 1
			if c > last_col then set last_col to c
		end if
	end repeat
	set tx to 34
	set tw to bw
	if map_y > 0 then
		set ty to map_y
	else if last_row is 0 then
		set ty to 57
	else if cols is 3 then
		set bottom_y to item last_row of {57, 357, 657}
		set ty to item last_row of {357, 657, 957}
		if wide_in_last then
			set ty to item last_row of {377, 677, 957}
		else if last_col is 1 and nchars <= 2000 then
			set tx to 269
			set tw to 465
			set ty to bottom_y
		else if last_col is 2 and nchars <= 650 then
			set tx to 502
			set tw to 232
			set ty to bottom_y
		end if
	else
		-- landscape grid: two columns, rows at 73 / 373 / 673
		set ty to item last_row of {357, 657, 957}
		if last_col is 1 and nchars <= 900 and not wide_in_last then
			set tx to 394
			set tw to 340
			set ty to item last_row of {73, 373, 673}
		end if
	end if
	tell application "Keynote"
		tell text item (idx of b) of slide i of theDoc
			set width to tw
			set tb_h to height
		end tell
	end tell
	if ty + tb_h > 1020 then
		tell application "Keynote" to set width of text item (idx of b) of slide i of theDoc to (w of b)
		return false
	end if
	tell application "Keynote" to set position of text item (idx of b) of slide i of theDoc to {tx, ty}
	return true
end place_body

on place_body_top(theDoc, i, bw)
	set b to my find_body(my read_slide_texts(theDoc, i))
	if b is missing value then return
	tell application "Keynote"
		tell text item (idx of b) of slide i of theDoc
			set width to bw
			set position to {34, 57}
		end tell
	end tell
end place_body_top

-- The slide showing in Keynote, as its position in the file. Keynote's own
-- "slide number" leaves skipped slides out, so it can't be used as an index.
on current_slide_index(theDoc)
	-- Keynote's slide number counts only the slides that aren't skipped, so
	-- the showing slide is the n-th one that isn't skipped (one request,
	-- instead of comparing slides one by one, which takes ~1 s a slide).
	tell application "Keynote"
		set cs to current slide of theDoc
		set sk_cs to skipped of cs
		set n to slide number of cs
		set sk to skipped of every slide of theDoc
	end tell
	if not sk_cs then
		set seen to 0
		repeat with k from 1 to count of sk
			if not (item k of sk) then
				set seen to seen + 1
				if seen is n then return k
			end if
		end repeat
	end if
	-- a skipped slide is showing: compare slides one by one
	tell application "Keynote"
		repeat with k from 1 to count of sk
			if (slide k of theDoc) is cs then return k
		end repeat
	end tell
	return n
end current_slide_index

-- The number Keynote shows for slide i (skipped slides aren't numbered),
-- so messages match what the inspector sees.
on shown_number(theDoc, i)
	try
		tell application "Keynote"
			if skipped of slide i of theDoc then return (i as text) & " (skipped)"
			return (slide number of slide i of theDoc) as text
		end tell
	on error
		return i as text
	end try
end shown_number

-- =====================================================
-- PROGRAM 1: ORGANIZE ALL SLIDES
-- =====================================================
on program_organize_all(theDoc, keep_order)
	my init_arrows(theDoc)
	my prog_start(1, "Front pages")
	my front_pages(theDoc)
	set n_pages to 0
	set n_condensed to 0
	set n_added to 0
	set i to 1
	tell application "Keynote" to set total0 to count of slides of theDoc
	my prog_start(total0, "Organizing the pages")
	repeat
		tell application "Keynote" to set nslides to count of slides of theDoc
		if i > nslides then exit repeat
		my prog_step(i, "Slide " & i & " of " & nslides)
		set add to 0
		if my is_condition_slide(theDoc, i) and my is_condensed_page(theDoc, i) then
			set n_condensed to n_condensed + 1
		else if my is_condition_slide(theDoc, i) then
			try
				set add to my organize_slide(theDoc, i, keep_order, true, my start_number(theDoc, i))
				set n_pages to n_pages + 1
				set n_added to n_added + add
			on error errMsg
				-- skip any page the failed step added, so nothing is redone
				tell application "Keynote" to set add to (count of slides of theDoc) - nslides
				my add_note("Slide " & (my shown_number(theDoc, i)) & " (" & (my slide_title_text(theDoc, i)) & "): " & errMsg)
			end try
		end if
		set i to i + 1 + add
	end repeat
	set s to "Organized " & n_pages & " Observed Condition pages"
	if n_added > 0 then set s to s & " and added " & n_added & " cont'd page(s)"
	if n_condensed > 0 then my add_note(n_condensed & " page(s) hold more than one Observed Condition section (condensed), so they were left alone. Run \"Whole report – expand condensed pages\" (re-inspection tools) first to organize them.")
	return s & "."
end program_organize_all

-- =====================================================
-- PROGRAMS 2 AND 3: FIX ONE SLIDE
-- =====================================================
on program_fix_slide(theDoc, keep_order, with_arrows)
	if arg_slide > 0 then
		set i to arg_slide
	else
		set i to my current_slide_index(theDoc)
	end if
	if not my is_condition_slide(theDoc, i) then
		return "Slide " & (my shown_number(theDoc, i)) & " isn't a visible Observed Condition page, so nothing was changed."
	end if
	if my is_condensed_page(theDoc, i) then
		return "Slide " & (my shown_number(theDoc, i)) & " holds more than one Observed Condition section (a condensed page), so nothing was changed. Run \"Whole report – expand condensed pages\" (re-inspection tools) first, or organize pages before condensing."
	end if
	if with_arrows then my init_arrows(theDoc)
	set add to my organize_slide(theDoc, i, keep_order, with_arrows, my start_number(theDoc, i))
	set s to "Slide " & (my shown_number(theDoc, i)) & " organized"
	if add > 0 then set s to s & " (" & add & " cont'd page(s) added)"
	return s & "."
end program_fix_slide

-- =====================================================
-- PROGRAM 4: CONDENSE SLIDES
-- =====================================================
-- Same merge rule as 2.2 (a page moves up onto the page before when it
-- fits, section_offset apart), but only between visible Observed Condition
-- pages, and it checks the paste landed before deleting anything.
-- Smarter condense (Plan 2.3), in two passes:
-- 1. Measure every visible Observed Condition page, then work out the
--    fewest pages the sections fit on with tight spacing (a section is
--    never split or reordered). When several layouts give that same
--    page count, take the most even one (the fullest page as empty as
--    possible).
-- 2. On each page that holds more than one section, share the room
--    that is left between the sections (up to CONDENSE_MAX_GAP each),
--    so a page with room breathes and a full page stays tight.
-- The spacing only uses room that is already free, so it never adds a page.
on program_condense(theDoc)
	-- pass 1a: measure (nothing changes yet)
	tell application "Keynote" to set nslides to count of slides of theDoc
	my prog_start(nslides, "Measuring pages")
	set runs to {}
	set cur_run to {}
	repeat with i from 1 to nslides
		my prog_step(i, "Slide " & i & " of " & nslides)
		tell application "Keynote" to set sk to skipped of slide i of theDoc
		if not sk then
			set is_cond to my is_condition_title(my slide_title_text(theDoc, i))
			set B to {false, 0, 0}
			if is_cond then set B to my content_bounds(theDoc, i)
			if is_cond and (item 1 of B) then
				-- {slide, top, bottom, height when joined to the page before, same section?, body top}
				set ttl to my strip_contd(my slide_title_text(theDoc, i))
				set btop to my body_top(theDoc, i, item 3 of B)
				set same to false
				if (count of cur_run) > 0 then set same to (ttl is (item 7 of (last item of cur_run)))
				set jh to (item 3 of B) - (item 2 of B)
				if same then set jh to (item 3 of B) - btop + SAME_SECTION_GAP
				set end of cur_run to {i, item 2 of B, item 3 of B, jh, same, btop, ttl}
			else
				-- any other visible page (or an empty one) ends the run
				if (count of cur_run) > 1 then set end of runs to cur_run
				set cur_run to {}
			end if
		end if
	end repeat
	if (count of cur_run) > 1 then set end of runs to cur_run

	-- pass 1b + 2: the plan for each run, as {slide, shift} moves onto a page
	set jobs to {}
	set spaced to 0
	repeat with r in runs
		set r to contents of r
		repeat with g in my condense_plan(r)
			set g to contents of g
			set a to item 1 of g
			set z to item 2 of g
			if z > a then
				-- the room is shared between different sections only: a cont'd
				-- page of the same section just continues under it
				set k to 1
				set fill to item 3 of (item a of r)
				repeat with m from (a + 1) to z
					set fill to fill + (item 4 of (item m of r))
					if not (item 5 of (item m of r)) then set k to k + 1
				end repeat
				set room to CONDENSE_BOTTOM - fill
				if room < 0 or k is 1 then set room to 0
				set gap to room / k
				if gap > CONDENSE_MAX_GAP then set gap to CONDENSE_MAX_GAP
				set gap to (round gap rounding down)
				if gap > 0 then set spaced to spaced + 1
				set cursor to item 3 of (item a of r)
				set moves to {}
				repeat with m from (a + 1) to z
					set blk to item m of r
					if item 5 of blk then
						-- same section: its repeated title goes, the rest sits at the usual spacing
						set cursor to cursor + SAME_SECTION_GAP
						set end of moves to {item 1 of blk, cursor - (item 6 of blk), true}
						set cursor to cursor + (item 3 of blk) - (item 6 of blk)
					else
						set cursor to cursor + gap
						set end of moves to {item 1 of blk, cursor - (item 2 of blk), false}
						set cursor to cursor + (item 3 of blk) - (item 2 of blk)
					end if
				end repeat
				set end of jobs to {item 1 of (item a of r), moves}
			end if
		end repeat
	end repeat

	-- carry it out from the last page back, so the slides still to do keep their place
	set n_moves to 0
	repeat with j in jobs
		set n_moves to n_moves + (count of (item 2 of j))
	end repeat
	if n_moves is 0 then return "Condense: nothing was changed. No section fits on the page before it."
	my prog_start(n_moves, "Condensing pages")
	set merged to 0
	repeat with jn from (count of jobs) to 1 by -1
		set j to item jn of jobs
		set target_i to item 1 of j
		set moves to item 2 of j
		repeat with mn from (count of moves) to 1 by -1
			set mv to item mn of moves
			my merge_into(theDoc, item 1 of mv, target_i, item 2 of mv, item 3 of mv)
			set merged to merged + 1
			my prog_step(merged, "Moved " & merged & " of " & n_moves & " page(s)")
		end repeat
	end repeat
	set msg to "Condensed: " & merged & " page(s) merged into the page before."
	if spaced > 0 then set msg to msg & " Sections spaced out evenly on " & spaced & " page(s) that had room."
	return msg
end program_condense

-- r: one run of section pages, each {slide, top, bottom}. Returns the
-- pages as {first, last, fill} (positions in r): the fewest pages, and of
-- those the layout whose fullest page is emptiest.
on condense_plan(r)
	set n to count of r
	set best_pages to {0}
	set best_fill to {0}
	set best_from to {0}
	repeat with j from 1 to n
		set bp to 999999
		set bf to 999999
		set bfrom to 0
		repeat with i from 0 to (j - 1)
			-- page holding sections i+1 .. j: the first stays where it is
			set fill to item 3 of (item (i + 1) of r)
			repeat with m from (i + 2) to j
				set fill to fill + (item 4 of (item m of r))
			end repeat
			if (j - i) is 1 or fill <= CONDENSE_FIT then
				set p to (item (i + 1) of best_pages) + 1
				set f to item (i + 1) of best_fill
				if fill > f then set f to fill
				if p < bp or (p = bp and f < bf) then
					set bp to p
					set bf to f
					set bfrom to i
				end if
			end if
		end repeat
		set end of best_pages to bp
		set end of best_fill to bf
		set end of best_from to bfrom
	end repeat
	set groups to {}
	set j to n
	repeat while j > 0
		set i to item (j + 1) of best_from
		set beginning of groups to {i + 1, j}
		set j to i
	end repeat
	return groups
end condense_plan

-- {has_content, top, bottom} of what is on the page (page number excluded)
on content_bounds(theDoc, i)
	set top to 9999
	set bottom to 0
	set has to false
	tell application "Keynote"
		tell slide i of theDoc
			set all_pos to {}
			set all_h to {}
			set all_w to {}
			repeat with cls in {"text item", "image", "shape", "group"}
				try
					if (contents of cls) is "text item" then
						set all_pos to all_pos & (position of every text item)
						set all_h to all_h & (height of every text item)
						set all_w to all_w & (width of every text item)
					else if (contents of cls) is "image" then
						set all_pos to all_pos & (position of every image)
						set all_h to all_h & (height of every image)
						set all_w to all_w & (width of every image)
					else if (contents of cls) is "shape" then
						set all_pos to all_pos & (position of every shape)
						set all_h to all_h & (height of every shape)
						set all_w to all_w & (width of every shape)
					else
						set all_pos to all_pos & (position of every group)
						set all_h to all_h & (height of every group)
						set all_w to all_w & (width of every group)
					end if
				end try
			end repeat
		end tell
	end tell
	repeat with k from 1 to count of all_pos
		set p to item k of all_pos
		set x to item 1 of p
		set y to item 2 of p
		set hh to item k of all_h
		set ww to item k of all_w
		if not (x > 700 and y > 950 and ww < 60) and not my is_top_badge(x, y, ww, hh) then
			if my overlaps_page(x, y, ww, hh) then
				if y < top then set top to y
				if (y + hh) > bottom then set bottom to (y + hh)
				set has to true
			end if
		end if
	end repeat
	return {has, top, bottom}
end content_bounds

-- top of what is on the page below its section title (page number and
-- Re-Inspection label left out); "bottom" if there is nothing else
on body_top(theDoc, i, bottom)
	set t to bottom
	tell application "Keynote"
		tell slide i of theDoc
			set L to {}
			try
				set L to L & every image
			end try
			try
				set L to L & every shape
			end try
			try
				set L to L & every group
			end try
			try
				set L to L & every text item
			end try
			repeat with itm in L
				try
					set p to position of itm
					set x to item 1 of p
					set y to item 2 of p
					set ww to width of itm
					set hh to height of itm
					set skip to (x > 700 and y > 950 and ww < 60) or my is_top_badge(x, y, ww, hh) or not my overlaps_page(x, y, ww, hh)
					if not skip and y < 50 and (class of itm) is text item then
						if (my trim(object text of itm)) starts with "Observed Condition" then set skip to true
					end if
					if not skip and y < t then set t to y
				end try
			end repeat
		end tell
	end tell
	return t
end body_top

on count_items(theDoc, i)
	tell application "Keynote" to return count of iwork items of slide i of theDoc
end count_items

-- Copy and paste go to Keynote's front window, so this report's window
-- must be in front (another open report would get the keystrokes).
on bring_to_front(theDoc)
	tell application "Keynote"
		activate
		try
			set index of (first window whose document is theDoc) to 1
		end try
	end tell
	delay 0.2
end bring_to_front

on check_front(theDoc)
	tell application "Keynote"
		set ok to false
		try
			set ok to ((id of front document) is (id of theDoc))
		end try
		set fa to frontmost
	end tell
	if not ok or not fa then error "Condense stopped: Keynote or this report wasn't in front, so nothing was pasted. Close other reports, keep Keynote in front and run it again."
end check_front

-- the Re-Inspection label (80 x 17 at the top right): one per page, so it
-- doesn't move with a section
on is_top_badge(x, y, ww, hh)
	return (y <= 50 and hh < 40 and ww <= 120 and x > 600)
end is_top_badge

-- Moves everything on page i (section title included, as 2.2) up onto
-- page prev_i by copy and paste, then deletes page i. The work is done on
-- a copy of page i: if the paste doesn't land, the copy goes and page i is
-- left exactly as it was.
on merge_into(theDoc, i, prev_i, shift_y, drop_title)
	-- a busy Keynote can take longer than the usual 2 minutes to answer
	with timeout of 600 seconds
		tell application "Keynote" to duplicate slide i of theDoc to after slide i of theDoc
		set w to i + 1
		-- off-page items, the page number and the Re-Inspection label stay behind
		tell application "Keynote"
			tell slide w of theDoc
				repeat with k from (count of iwork items) to 1 by -1
					try
						set itm to iwork item k
						set p to position of itm
						set ww to width of itm
						set hh to height of itm
						set x to item 1 of p
						set y to item 2 of p
						set is_title to false
						if drop_title and y < 50 and (class of itm) is text item then
							set is_title to ((my trim(object text of itm)) starts with "Observed Condition")
						end if
						if is_title or (x > 700 and y > 950 and ww < 60) or not my overlaps_page(x, y, ww, hh) or my is_top_badge(x, y, ww, hh) then
							delete itm
						else
							set position of itm to {x, y + shift_y}
						end if
					end try
				end repeat
			end tell
		end tell
		set n_moving to my count_items(theDoc, w)
		set img_moving to my count_images(theDoc, w)
		set n_before to my count_items(theDoc, prev_i)
		set img_before to my count_images(theDoc, prev_i)
		if n_moving is 0 then
			tell application "Keynote"
				delete slide w of theDoc
				delete slide i of theDoc
			end tell
			return
		end if
		my bring_to_front(theDoc)
		tell application "Keynote" to set current slide of theDoc to slide w of theDoc
		delay 0.4
		my check_front(theDoc)
		tell application "System Events"
			keystroke "a" using command down
			delay 0.3
			keystroke "c" using command down
			delay 0.4
		end tell
		tell application "Keynote" to set current slide of theDoc to slide prev_i of theDoc
		delay 0.4
		my check_front(theDoc)
		tell application "System Events" to keystroke "v" using command down
		-- wait until the paste lands (up to ~8 s): every photo, and the rest
		-- give or take a built-in placeholder Keynote won't paste
		set landed to false
		repeat 40 times
			delay 0.2
			if (my count_images(theDoc, prev_i)) >= img_before + img_moving and (my count_items(theDoc, prev_i)) >= n_before + n_moving - 2 then
				set landed to true
				exit repeat
			end if
		end repeat
		if not landed then
			tell application "Keynote"
				-- anything that did arrive goes again, so nothing is doubled
				set n_now to count of iwork items of slide prev_i of theDoc
				if n_now > n_before then
					repeat with k from n_now to (n_before + 1) by -1
						try
							delete iwork item k of slide prev_i of theDoc
						end try
					end repeat
				end if
				delete slide w of theDoc
			end tell
			set a_n to my shown_number(theDoc, i)
			set b_n to my shown_number(theDoc, prev_i)
			error "Condense stopped at slide " & a_n & ": the paste onto slide " & b_n & " didn't land, so slide " & a_n & " was left as it was. Keep Keynote in front and run Condense again."
		end if
		tell application "Keynote"
			delete slide w of theDoc
			delete slide i of theDoc
		end tell
	end timeout
end merge_into

on count_images(theDoc, i)
	tell application "Keynote" to return count of images of slide i of theDoc
end count_images

-- =====================================================
-- RE-INSPECTION
-- =====================================================
-- A re-inspection report starts as the original report. Photos already
-- sitting in a grid slot (within 10 pt), or with their own Item Image
-- label under them, are the original's: they keep their labels and
-- numbers. Any other photo is new from this visit: it
-- gets the next free slot, the next Item Image number and an arrow.
-- A template page added at this visit (red title or a keyword label)
-- is organized the normal way.

on at_slot(p, G)
	repeat with c in (slots of G)
		if my near(x of p, item 1 of c, 10) and my near(y of p, item 2 of c, 10) then return true
	end repeat
	return false
end at_slot

-- the Item Image label that belongs to a photo: just under its bottom-left corner
on label_for_photo(p, tlist, taken)
	repeat with r in tlist
		set r to contents of r
		if my is_item_label(r) and my overlaps_page(x of r, y of r, w of r, h of r) then
			if taken does not contain (idx of r) then
				if my near(y of r, (y of p) + (h of p) + 6, 15) and my near(x of r, x of p, 15) then return r
			end if
		end if
	end repeat
	return missing value
end label_for_photo

on label_num(r)
	try
		return (text 11 thru -1 of (my trim(txt of r))) as integer
	on error
		return 0
	end try
end label_num

on is_fresh_page(theDoc, i, tlist, title_rec)
	repeat with r in tlist
		if my is_page_label(contents of r) then return true
	end repeat
	if title_rec is missing value then return false
	try
		tell application "Keynote" to set c to color of character 1 of object text of text item (idx of title_rec) of slide i of theDoc
		if (item 1 of c) > 50000 and (item 2 of c) < 10000 and (item 3 of c) < 10000 then return true
	end try
	return false
end is_fresh_page

-- New photos into the free slots: normal, landscape, wide, then the map,
-- each in reading order, each taking the first free slot it is allowed in.
on assign_fill(photos, G, occ_in)
	set occ to {}
	repeat with b in occ_in
		set end of occ to (contents of b)
	end repeat
	set maxs to count of (slots of G)
	set ordered to {}
	repeat with want in {"photo", "land", "wide", "map"}
		set keyed to {}
		repeat with p in photos
			set p to contents of p
			if (typ of p) is (contents of want) then
				set cy to (y of p) + (h of p) / 2
				set end of keyed to {key:((cy div 300) * 10000 + (x of p)), ph:p}
			end if
		end repeat
		repeat with e in my sort_by_key(keyed)
			set end of ordered to ph of e
		end repeat
	end repeat
	set placed to {}
	set extra to {}
	repeat with p in ordered
		set p to contents of p
		set sp to my span_of(typ of p, G)
		set found to 0
		repeat with s in my valid_slots(typ of p, G)
			set s to contents of s
			set free to true
			repeat with q from s to (s + sp - 1)
				if q > maxs then
					set free to false
				else if item q of occ then
					set free to false
				end if
			end repeat
			if free then
				set found to s
				exit repeat
			end if
		end repeat
		if found > 0 then
			repeat with q from found to (found + sp - 1)
				set item q of occ to true
			end repeat
			set end of placed to {ph:p, slot:found}
		else
			set end of extra to p
		end if
	end repeat
	return {placed:placed, extra:extra}
end assign_fill

-- how: "new"    re-inspection: originals stay, new photos placed, arrows on new
--      "snap"   every photo snaps to its nearest slot; no arrows; labels kept
--      "allnew" a cont'd page made for new photos: all of them are new
-- Returns the number of pages added after this one.
on organize_reinsp_slide(theDoc, i, how, start_num)
	set S to my read_slide(theDoc, i)
	set tlist to tlist of S
	set ilist to ilist of S
	set title_rec to my find_title(tlist)
	set title_text to ""
	if title_rec is not missing value then set title_text to my trim(txt of title_rec)
	set bw to my body_width_for(title_text)
	set base_title to my strip_contd(title_text)
	if how is not "allnew" then
		if my is_fresh_page(theDoc, i, tlist, title_rec) then
			if how is "snap" then return my organize_slide(theDoc, i, true, false, start_num)
			return my organize_slide(theDoc, i, false, true, start_num)
		end if
	end if

	set photos to {}
	set is_land to false
	repeat with r in ilist
		set r to contents of r
		if my is_photo_type(typ of r) and my center_on_page(x of r, y of r, w of r, h of r) then
			set end of photos to r
			if (typ of r) is "land" then set is_land to true
		end if
	end repeat
	set G to my grid_for(is_land)
	set olds to {}
	set news to {}
	repeat with p in photos
		set p to contents of p
		if how is "snap" then
			set end of olds to p
		else if how is "allnew" then
			set end of news to p
		else if my at_slot(p, G) then
			set end of olds to p
		else if (my label_for_photo(p, tlist, {})) is not missing value then
			set end of olds to p
		else
			set end of news to p
		end if
	end repeat
	set A to my assign_keep(olds, G)
	set placed_old to placed of A
	set news to news & (extra of A)
	set maxs to count of (slots of G)
	set occ to {}
	repeat maxs times
		set end of occ to false
	end repeat
	repeat with e in placed_old
		repeat with q from (slot of e) to ((slot of e) + (my span_of(typ of (ph of e), G)) - 1)
			if q <= maxs then set item q of occ to true
		end repeat
	end repeat
	set B to my assign_fill(news, G, occ)
	set placed_new to placed of B
	set extra to extra of B

	-- more photos than slots: split first, before anything moves (as organize_slide)
	if (count of extra) > 0 then
		if (count of photos) > 90 then error "more than 90 photos on one page."
		set pidx to {}
		repeat with e in (placed_old & placed_new)
			set end of pidx to idx of (ph of e)
		end repeat
		set eidx to {}
		repeat with p in extra
			set end of eidx to idx of (contents of p)
		end repeat
		tell application "Keynote" to duplicate slide i of theDoc to after slide i of theDoc
		my delete_items(theDoc, i + 1, "image", pidx)
		my delete_items(theDoc, i, "image", eidx)
		set b to my find_body(my read_slide_texts(theDoc, i))
		if b is not missing value then my delete_items(theDoc, i, "text item", {idx of b})
		my clean_copy(theDoc, i + 1, true, true, base_title & my contd_suffix())
		set n_left to 0
		repeat with r in (ilist of (my read_slide(theDoc, i)))
			set r to contents of r
			if my is_photo_type(typ of r) and my center_on_page(x of r, y of r, w of r, h of r) then set n_left to n_left + 1
		end repeat
		if n_left > ((count of placed_old) + (count of placed_new)) then error "couldn't split the page (" & n_left & " photos still on it). Undo with Cmd-Z."
		my organize_reinsp_slide(theDoc, i, how, start_num)
		set next_num to (my max_label_number(theDoc, i)) + 1
		set copy_how to "allnew"
		if how is "snap" then set copy_how to "snap"
		set added to my organize_reinsp_slide(theDoc, i + 1, copy_how, next_num)
		return 1 + added
	end if

	-- 1. note each original's label before anything moves
	set taken to {}
	set old_labels to {}
	repeat with e in placed_old
		set lab to my label_for_photo(ph of e, tlist, taken)
		if lab is not missing value then
			set end of taken to (idx of lab)
			if label_style is missing value then my capture_label_style(theDoc, i, idx of lab)
		end if
		set end of old_labels to lab
	end repeat
	if label_style is missing value then
		repeat with r in tlist
			set r to contents of r
			if my is_item_label(r) then
				my capture_label_style(theDoc, i, idx of r)
				exit repeat
			end if
		end repeat
	end if

	-- 2. photos to their slots, labels with them
	tell application "Keynote"
		tell slide i of theDoc
			repeat with e in (placed_old & placed_new)
				set position of image (idx of (ph of e)) to (item (slot of e) of (slots of G))
			end repeat
		end tell
	end tell
	set n to start_num - 1
	set k to 0
	repeat with e in placed_old
		set k to k + 1
		set lab to item k of old_labels
		if lab is not missing value then
			set lxy to my label_xy(contents of e, G)
			tell application "Keynote" to set position of text item (idx of lab) of slide i of theDoc to lxy
			set m to my label_num(lab)
			if m > n then set n to m
		end if
	end repeat

	-- 3. new labels: originals that had none, then the new photos
	set k to 0
	repeat with e in placed_old
		set k to k + 1
		if (item k of old_labels) is missing value then
			set n to n + 1
			set lxy to my label_xy(contents of e, G)
			my make_label(theDoc, i, "Item Image " & n, item 1 of lxy, item 2 of lxy)
		end if
	end repeat
	repeat with e in placed_new
		set n to n + 1
		set lxy to my label_xy(contents of e, G)
		my make_label(theDoc, i, "Item Image " & n, item 1 of lxy, item 2 of lxy)
	end repeat

	-- 4. labels with no photo, and keyword labels, go (new labels came last,
	--    so the old numbers are still right)
	set dels to {}
	repeat with r in tlist
		set r to contents of r
		if my is_item_label(r) and my overlaps_page(x of r, y of r, w of r, h of r) then
			if taken does not contain (idx of r) then set end of dels to (idx of r)
		else if my is_page_label(r) then
			set end of dels to (idx of r)
		end if
	end repeat
	my delete_items(theDoc, i, "text item", dels)

	-- 5. arrows on the new photos (not on a floor elevation map)
	if how is not "snap" then
		set afile to my arrow_file_for(title_text)
		if afile is not "" then
			repeat with e in placed_new
				set p to ph of e
				if (typ of p) is not "map" then
					set c to item (slot of e) of (slots of G)
					my add_arrow(theDoc, i, afile, item 1 of c, item 2 of c, w of p, h of p)
				end if
			end repeat
		end if
	end if

	-- 6. body text under / beside the photos, or on a text-only cont'd page
	if (my find_body(my read_slide_texts(theDoc, i))) is missing value then return 0
	set fits to my place_body(theDoc, i, placed_old & placed_new, G, bw)
	if fits then return 0
	tell application "Keynote" to duplicate slide i of theDoc to after slide i of theDoc
	set b to my find_body(my read_slide_texts(theDoc, i))
	if b is not missing value then my delete_items(theDoc, i, "text item", {idx of b})
	my clean_copy(theDoc, i + 1, false, true, base_title & my contd_suffix())
	my place_body_top(theDoc, i + 1, bw)
	return 1
end organize_reinsp_slide

on program_reinsp_all(theDoc)
	my init_arrows(theDoc)
	set n_pages to 0
	set n_condensed to 0
	set n_added to 0
	set i to 1
	tell application "Keynote" to set total0 to count of slides of theDoc
	my prog_start(total0, "Placing the new photos")
	repeat
		tell application "Keynote" to set nslides to count of slides of theDoc
		if i > nslides then exit repeat
		my prog_step(i, "Slide " & i & " of " & nslides)
		set add to 0
		if my is_condition_slide(theDoc, i) and my is_condensed_page(theDoc, i) then
			set n_condensed to n_condensed + 1
		else if my is_condition_slide(theDoc, i) then
			try
				set add to my organize_reinsp_slide(theDoc, i, "new", my start_number(theDoc, i))
				set n_pages to n_pages + 1
				set n_added to n_added + add
			on error errMsg
				tell application "Keynote" to set add to (count of slides of theDoc) - nslides
				my add_note("Slide " & (my shown_number(theDoc, i)) & " (" & (my slide_title_text(theDoc, i)) & "): " & errMsg)
			end try
		end if
		set i to i + 1 + add
	end repeat
	set s to "Checked " & n_pages & " Observed Condition pages for new photos"
	if n_added > 0 then set s to s & " and added " & n_added & " cont'd page(s)"
	if n_condensed > 0 then my add_note(n_condensed & " page(s) hold more than one Observed Condition section (condensed), so they were left alone. Run \"Whole report – expand condensed pages\" (re-inspection tools) first to organize them.")
	return s & "."
end program_reinsp_all

on program_reinsp_slide(theDoc, how)
	if arg_slide > 0 then
		set i to arg_slide
	else
		set i to my current_slide_index(theDoc)
	end if
	if not my is_condition_slide(theDoc, i) then
		return "Slide " & (my shown_number(theDoc, i)) & " isn't a visible Observed Condition page, so nothing was changed."
	end if
	if my is_condensed_page(theDoc, i) then
		return "Slide " & (my shown_number(theDoc, i)) & " holds more than one Observed Condition section (a condensed page), so nothing was changed. Run \"Whole report – expand condensed pages\" (re-inspection tools) first, or organize pages before condensing."
	end if
	if how is "new" then my init_arrows(theDoc)
	set add to my organize_reinsp_slide(theDoc, i, how, my start_number(theDoc, i))
	set s to "Slide " & (my shown_number(theDoc, i)) & " organized"
	if add > 0 then set s to s & " (" & add & " cont'd page(s) added)"
	return s & "."
end program_reinsp_slide

-- ---------- Expand: one section per page ----------
-- A condensed page holds several "Observed Condition" sections. Each one
-- after the first goes onto its own page (Keynote's duplicate slide, no
-- clipboard), moved up to the top. Then page 2 gets the red
-- Re-Inspection Date / Report Date lines if it doesn't have them.
on program_expand(theDoc)
	set n_split to 0
	set i to 1
	tell application "Keynote" to set total0 to count of slides of theDoc
	my prog_start(total0, "Expanding condensed pages")
	repeat
		tell application "Keynote" to set nslides to count of slides of theDoc
		if i > nslides then exit repeat
		my prog_step(i, "Slide " & i & " of " & nslides)
		if my is_condition_slide(theDoc, i) then
			set t to my slide_title_text(theDoc, i)
			if t does not contain "Concrete cracking/spalling from steel rebar rusting" then
				set sy to my second_section_y(theDoc, i)
				if sy > 0 then
					my split_section(theDoc, i, sy)
					set n_split to n_split + 1
				end if
			end if
		end if
		set i to i + 1
	end repeat
	set added_fields to my add_reinsp_fields(theDoc)
	set s to "Expanded: " & n_split & " section(s) moved onto their own page."
	if added_fields then set s to s & " Added the Re-Inspection Date and Report Date lines on page 2."
	return s
end program_expand

-- a condensed page: two Observed Condition sections, one under the other
on is_condensed_page(theDoc, i)
	return (my second_section_y(theDoc, i)) > 0
end is_condensed_page

on second_section_y(theDoc, i)
	set ys to {}
	repeat with r in my read_slide_texts(theDoc, i)
		set r to contents of r
		if my overlaps_page(x of r, y of r, w of r, h of r) and (my trim(txt of r)) starts with "Observed Condition" then set end of ys to (y of r)
	end repeat
	if (count of ys) < 2 then return 0
	set first_y to 99999
	repeat with v in ys
		if (contents of v) < first_y then set first_y to contents of v
	end repeat
	set second_y to 99999
	repeat with v in ys
		set v to contents of v
		if v > first_y + 100 and v < second_y then set second_y to v
	end repeat
	if second_y is 99999 then return 0
	return second_y
end second_section_y

on split_section(theDoc, i, sy)
	set shift_y to 26 - sy
	tell application "Keynote" to duplicate slide i of theDoc to after slide i of theDoc
	tell application "Keynote"
		-- the original keeps what is above the cut
		tell slide i of theDoc
			repeat with k from (count of iwork items) to 1 by -1
				try
					set itm to iwork item k
					set p to position of itm
					set ww to width of itm
					set hh to height of itm
					set x to item 1 of p
					set y to item 2 of p
					if not (x > 700 and y > 950 and ww < 60) then
						if my overlaps_page(x, y, ww, hh) and y >= sy - 5 then delete itm
					end if
				end try
			end repeat
		end tell
		-- the copy keeps the next section(s), moved up to the top
		tell slide (i + 1) of theDoc
			repeat with k from (count of iwork items) to 1 by -1
				try
					set itm to iwork item k
					set p to position of itm
					set ww to width of itm
					set hh to height of itm
					set x to item 1 of p
					set y to item 2 of p
					if not (x > 700 and y > 950 and ww < 60) then
						if not my overlaps_page(x, y, ww, hh) or y < sy - 5 then
							delete itm
						else
							set position of itm to {x, y + shift_y}
						end if
					end if
				end try
			end repeat
		end tell
	end tell
end split_section

on add_reinsp_fields(theDoc)
	tell application "Keynote" to set ns to count of slides of theDoc
	if ns < 2 then return false
	repeat with r in my read_slide_texts(theDoc, 2)
		if (txt of (contents of r)) contains "Re-Inspection Date" then return false
	end repeat
	set red_c to {65535, 0, 0}
	tell application "Keynote"
		tell slide 2 of theDoc
			set a to make new text item with properties {object text:"Re-Inspection Date:" & return & return & "Report Date:"}
			set font of object text of a to "Helvetica"
			set size of object text of a to 12
			set color of object text of a to red_c
			set width of a to 120
			set position of a to {195, 137}
			set b to make new text item with properties {object text:"tbd" & return & return & "tbd"}
			set font of object text of b to "Helvetica"
			set size of object text of b to 12
			set color of object text of b to red_c
			set width of b to 120
			set position of b to {314, 137}
		end tell
	end tell
	return true
end add_reinsp_fields

-- ---------- Condense, then the Re-Inspection label on every page ----------
on program_reinsp_condense(theDoc)
	set s to my program_condense(theDoc)
	set n to my add_reinsp_page_labels(theDoc)
	if n > 0 then set s to s & " Re-Inspection label added to " & n & " page(s)."
	return s
end program_reinsp_condense

-- 80 pt wide at the top right of every visible page from the cover to one
-- page past the last Observed Condition page (as Re-Inspection Tools 2.2).
on add_reinsp_page_labels(theDoc)
	set lf to my find_asset("Re-Inspection_Label.png")
	if lf is "" then
		my add_note("No Re-Inspection_Label.png found, so no Re-Inspection labels were added.")
		return 0
	end if
	tell application "Keynote" to set nslides to count of slides of theDoc
	set last_i to 0
	repeat with k from 1 to nslides
		if my is_condition_slide(theDoc, k) then set last_i to k
	end repeat
	if last_i is 0 then return 0
	set stop_i to last_i + 1
	if stop_i > nslides then set stop_i to nslides
	set n to 0
	repeat with k from 1 to stop_i
		tell application "Keynote" to set sk to skipped of slide k of theDoc
		if not sk then
			set has_one to false
			repeat with r in (ilist of (my read_slide(theDoc, k)))
				if (fname of (contents of r)) contains "Re-Inspection_Label" then set has_one to true
			end repeat
			if not has_one then
				tell application "Keynote"
					tell slide k of theDoc
						set ni to make new image with properties {file:(POSIX file lf)}
						set w0 to width of ni
						set h0 to height of ni
						set width of ni to 80
						set height of ni to h0 * 80 / w0
						set position of ni to {680, 7}
					end tell
				end tell
				set n to n + 1
			end if
		end if
	end repeat
	return n
end add_reinsp_page_labels

-- =====================================================
-- MODE, SETTINGS, PROGRESS
-- =====================================================
-- Mode comes from the job file prep writes (_bear/inspection.json, see
-- job-contract.md); older folders fall back to the folder name and page 2.
on detect_mode(theDoc)
	set warn to ""
	set jf to report_folder & "/_bear/inspection.json"
	if report_folder is not "" and my file_exists(jf) then
		set sv to my job_value("schema_version")
		try
			if (sv as integer) > 1 then set warn to "The prep file is a newer version (" & sv & ") than this program knows, so something in it may be missed."
		end try
		set rf to my job_value("Report File")
		if rf is not "" then
			tell application "Keynote" to set dn to name of theDoc
			if dn is not rf and (dn & ".key") is not rf then set warn to warn & " The prep file names a different report: " & rf
		end if
		set m to my job_value("Mode")
		if m is in {"standard", "reinspection", "drainage", "other"} then return {mode:m, why:"from the prep file", warn:warn}
	end if
	set fname to ""
	try
		set fname to do shell script "basename " & quoted form of report_folder
	end try
	if fname contains "REINSP" then return {mode:"reinspection", why:"from the folder name", warn:warn}
	if fname contains "drainage only" then return {mode:"drainage", why:"from the folder name", warn:warn}
	try
		repeat with r in my read_slide_texts(theDoc, 2)
			if (txt of (contents of r)) contains "Re-Inspection Date" then return {mode:"reinspection", why:"from page 2", warn:warn}
		end repeat
	end try
	return {mode:"standard", why:"no prep file found", warn:warn}
end detect_mode

on mode_name(m)
	if m is "reinspection" then return "Re-inspection"
	if m is "drainage" then return "Drainage only"
	if m is "other" then return "Other inspection type"
	return "Standard inspection"
end mode_name

-- Program files shipped with the app (Arrows, label image), else the
-- PRIMARY starter folder in Dropbox, else the report's own folder.
on find_asset(fname)
	set cands to {}
	if engine_dir is not "" then set end of cands to engine_dir & "/Arrows/" & fname
	set end of cands to (POSIX path of (path to home folder)) & "Library/CloudStorage/Dropbox-BEAREngineering/CA Completed Inspections/CA - Insp - Starter Folder - PRIMARY - MAKE A COPY DO NOT EDIT/Arrows/" & fname
	if report_folder is not "" then set end of cands to report_folder & "/Arrows/" & fname
	repeat with c in cands
		if my file_exists(contents of c) then
			-- Dropbox may keep it online-only: reading it downloads it
			try
				do shell script "/usr/bin/perl -e 'alarm 30; exec @ARGV' /bin/cat " & quoted form of (contents of c) & " > /dev/null"
			end try
			return contents of c
		end if
	end repeat
	return ""
end find_asset

on prog_start(n, desc)
	try
		set progress total steps to n
		set progress completed steps to 0
		set progress description to desc
		set progress additional description to ""
	end try
end prog_start

on prog_step(k, msg)
	try
		set progress completed steps to k
		set progress additional description to msg
	end try
end prog_step

-- =====================================================
-- THIS MAC'S SETUP (once per Mac)
-- Everything here stays on the Mac (Desktop, Dock, ~/.hammerspoon and a
-- note in ~/Library/Application Support/BEAR Keynote Tools), so updates
-- to the shared copy in Dropbox never undo it or ask for it again. The
-- hotkeys load straight from Dropbox, so they update by themselves too.
-- =====================================================
property SETUP_VERSION : "1"
property SU_DESKTOP : "Put a BEAR Keynote Tools icon on my Desktop"
property SU_DOCK : "Add BEAR Keynote Tools to my Dock"
property SU_KEYS : "Add the hotkeys (Apple's Shortcuts app, built into the Mac)"
property SU_KEYS_HS : "Use Hammerspoon for the hotkeys instead (if you already use it)"
property SU_OFFLINE : "Keep the tools downloaded, for use without internet (shows you where to click)"

on setup_note_file()
	return (POSIX path of (path to home folder)) & "Library/Application Support/BEAR Keynote Tools/setup-done"
end setup_note_file

on setup_done()
	return my file_exists(my setup_note_file())
end setup_done

on mark_setup_done()
	try
		set f to my setup_note_file()
		do shell script "mkdir -p " & quoted form of (do shell script "dirname " & quoted form of f) & " && echo " & SETUP_VERSION & " > " & quoted form of f
	end try
end mark_setup_done

-- the app in Dropbox (the program file sits in "Program Files" next to it,
-- or inside the app as its spare copy)
on tools_app_path()
	set d to engine_dir
	if d contains ".app/" then
		set o to offset of ".app/" in d
		return text 1 thru (o + 3) of d
	end if
	set a to (do shell script "dirname " & quoted form of d) & "/BEAR Keynote Tools.app"
	if my path_exists(a) then return a
	return ""
end tools_app_path

on tools_folder()
	set a to my tools_app_path()
	if a is "" then return ""
	return do shell script "dirname " & quoted form of a
end tools_folder

on hammerspoon_installed()
	return my path_exists("/Applications/Hammerspoon.app")
end hammerspoon_installed

on setup_mac(first_time)
	set app_p to my tools_app_path()
	if app_p is "" then
		display dialog "Setup couldn't find BEAR Keynote Tools.app next to its program files." buttons {"OK"} default button "OK" with title "BEAR Keynote Tools 3.0" with icon caution
		return
	end if
	set opts to {SU_DESKTOP, SU_DOCK, SU_KEYS, SU_OFFLINE}
	set defaults_ to opts
	if my hammerspoon_installed() then set end of opts to SU_KEYS_HS
	set p to "Choose what to set up on this Mac (Command-click to change the selection)."
	if first_time then set p to "Welcome! This is the first time BEAR Keynote Tools has run on this Mac." & return & return & p
	set p to p & return & return & "You only do this once: updates to the tools arrive through Dropbox by themselves. To run it again later, use \"Set up this Mac\" at the bottom of the menu."
	set pick to choose from list opts with title "BEAR Keynote Tools 3.0 – set up this Mac" with prompt p default items defaults_ OK button name "Set up" cancel button name "Skip" with multiple selections allowed
	my mark_setup_done()
	if pick is false then return
	set done to {}
	if pick contains SU_DESKTOP then set end of done to my setup_desktop_icon(app_p)
	if pick contains SU_DOCK then set end of done to my setup_dock(app_p)
	if pick contains SU_KEYS_HS then
		set end of done to my setup_hotkeys()
	else if pick contains SU_KEYS then
		set end of done to my setup_shortcuts()
	end if
	set msg to ""
	repeat with d in done
		set msg to msg & "- " & (contents of d) & return
	end repeat
	if pick contains SU_OFFLINE then
		set msg to msg & return & "Last step, by hand: Finder now shows the BEAR Keynote Tools folder in Dropbox, highlighted. Right-click it and choose \"Make available offline\". Nothing else in that folder needs touching."
		try
			do shell script "open -R " & quoted form of (my tools_folder())
		end try
	end if
	activate
	display dialog "Setup done:" & return & return & msg buttons {"OK"} default button "OK" with title "BEAR Keynote Tools 3.0 – set up this Mac"
end setup_mac

-- a Finder alias (not a copy), so the Desktop icon always opens the one shared app
on setup_desktop_icon(app_p)
	set dest to (POSIX path of (path to desktop folder)) & "BEAR Keynote Tools"
	if my path_exists(dest) then return "Desktop icon: there's already a \"BEAR Keynote Tools\" on the Desktop, so it was left alone."
	try
		set r to do shell script "/usr/bin/osascript -l JavaScript -e 'ObjC.import(\"Foundation\"); function run(a) { var d = $.NSURL.fileURLWithPath(a[0]).bookmarkDataWithOptionsIncludingResourceValuesForKeysRelativeToURLError(1024, $(), $(), $()); if (d.isNil()) return \"no\"; return $.NSURL.writeBookmarkDataToURLOptionsError(d, $.NSURL.fileURLWithPath(a[1]), 0, $()) ? \"ok\" : \"no\"; }' " & quoted form of app_p & " " & quoted form of dest
		if r is "ok" then return "Desktop icon: added. Double-click it to open the tools (it opens the shared copy in Dropbox)."
	end try
	return "Desktop icon: couldn't be made. In Dropbox, hold Command-Option and drag BEAR Keynote Tools.app onto the Desktop."
end setup_desktop_icon

on setup_dock(app_p)
	try
		set u to do shell script "/usr/bin/osascript -l JavaScript -e 'ObjC.import(\"Foundation\"); function run(a) { return $.NSURL.fileURLWithPath(a[0]).absoluteString.js; }' " & quoted form of app_p
		set cur to ""
		try
			set cur to do shell script "defaults read com.apple.dock persistent-apps"
		end try
		if cur contains "BEAR%20Keynote%20Tools.app" then return "Dock: already there."
		do shell script "defaults write com.apple.dock persistent-apps -array-add " & quoted form of ("<dict><key>tile-data</key><dict><key>file-data</key><dict><key>_CFURLString</key><string>" & u & "</string><key>_CFURLStringType</key><integer>15</integer></dict></dict></dict>") & " && killall Dock"
		return "Dock: added."
	on error e
		return "Dock: couldn't be added (" & e & "). Drag the Desktop icon into the Dock instead."
	end try
end setup_dock

-- The hotkeys as five Apple Shortcuts (signed files in Dropbox, made by
-- build.sh). Each loads the shared program from Dropbox when it runs, so
-- updates never need them added again. macOS only lets a person add a
-- shortcut and give it keys, so setup opens them and says what to click.
on setup_shortcuts()
	set d to (my tools_folder()) & "/Hotkeys (optional)/Shortcuts"
	set files_ to {}
	try
		set files_ to paragraphs of (do shell script "cd " & quoted form of d & " && ls *.shortcut")
	end try
	if (count of files_) is 0 then return "Hotkeys: the shortcut files aren't in Dropbox, so they weren't added."
	set have to ""
	try
		set have to do shell script "/usr/bin/shortcuts list"
	end try
	set opened to 0
	repeat with f in files_
		set f to contents of f
		set nm to text 1 thru -10 of f
		if (paragraphs of have) does not contain nm then
			do shell script "open " & quoted form of (d & "/" & f)
			set opened to opened + 1
			delay 1.5
		end if
	end repeat
	set keys_ to "In the Shortcuts app, for each BEAR shortcut: click it, click the (i) at the top right, choose Add Keyboard Shortcut and press Control-Option and its number (BEAR 1 = Control-Option-1, and so on). 1 whole report, 2 this page, 3 this page (manual order), 4 condense, 5 whole report (manual order). Also once: Shortcuts > Settings > Advanced > turn on Allow Running Scripts. The first time each runs, click Allow when it asks to control Keynote."
	if opened is 0 then return "Hotkeys: the five BEAR shortcuts are already in Shortcuts. " & keys_
	return "Hotkeys: the Shortcuts app opened " & opened & " BEAR shortcut(s): click Add Shortcut on each. Then: " & keys_
end setup_shortcuts

-- ~/.hammerspoon/bear_keynote.lua becomes a two-line stub that loads the
-- shared copy in Dropbox, so hotkey updates arrive by themselves
on setup_hotkeys()
	set shared to (my tools_folder()) & "/Hotkeys (optional)/bear_keynote.lua"
	if not my file_exists(shared) then return "Hotkeys: the shared hotkeys file isn't in Dropbox, so they weren't set up."
	set hs_dir to (POSIX path of (path to home folder)) & ".hammerspoon"
	set stub to hs_dir & "/bear_keynote.lua"
	set init to hs_dir & "/init.lua"
	try
		do shell script "mkdir -p " & quoted form of hs_dir
		if my file_exists(stub) then
			set old to do shell script "cat " & quoted form of stub
			if old does not contain "BEAR Keynote" and old does not contain "bear_keynote" then return "Hotkeys: ~/.hammerspoon/bear_keynote.lua is someone else's file, so it was left alone."
			do shell script "cp " & quoted form of stub & " " & quoted form of (stub & ".bak")
		end if
		set lua to "-- BEAR Keynote Tools hotkeys: loads the shared copy in Dropbox, so updates arrive by themselves" & linefeed & "return dofile(" & my lua_string(shared) & ")" & linefeed
		do shell script "printf '%s' " & quoted form of lua & " > " & quoted form of stub
		set has_line to false
		if my file_exists(init) then
			try
				do shell script "grep -q 'require(\"bear_keynote\")' " & quoted form of init
				set has_line to true
			end try
		end if
		if not has_line then do shell script "printf '\\nrequire(\"bear_keynote\")\\n' >> " & quoted form of init
		-- reload Hammerspoon (start it if needed) so the hotkeys work now
		set reloaded to false
		try
			do shell script "for h in /opt/homebrew/bin/hs /usr/local/bin/hs; do [ -x $h ] && $h -c 'hs.reload()' && exit 0; done; exit 1"
			set reloaded to true
		end try
		if not reloaded then
			do shell script "open -g -a Hammerspoon"
			return "Hotkeys: set up. If they don't work yet, click the Hammerspoon icon in the menu bar and choose Reload Config. In Keynote: Control-Option-1 whole report, 2 this page, 3 this page (manual order), 4 condense, 5 whole report (manual order)."
		end if
		return "Hotkeys: on. In Keynote: Control-Option-1 whole report, 2 this page, 3 this page (manual order), 4 condense, 5 whole report (manual order). Hammerspoon may ask for permissions the first time."
	on error e
		return "Hotkeys: couldn't be set up (" & e & ")."
	end try
end setup_hotkeys

on lua_string(t)
	set AppleScript's text item delimiters to "\\"
	set parts to text items of t
	set AppleScript's text item delimiters to "\\\\"
	set t to parts as text
	set AppleScript's text item delimiters to "\""
	set parts to text items of t
	set AppleScript's text item delimiters to "\\\""
	set t to parts as text
	set AppleScript's text item delimiters to ""
	return "\"" & t & "\""
end lua_string

-- =====================================================
-- THE APP'S MENU
-- =====================================================
property STD_ITEMS : {"Whole report – organize, standard photo order", "Whole report – organize, keep my manual photo order", "This page only – organize, standard photo order", "This page only – organize, keep my manual photo order", "Whole report – condense pages", "Switch to re-inspection tools...", "Set up this Mac (Desktop icon, Dock, hotkeys)..."}
property RE_ITEMS : {"Whole report – place the new photos", "This page only – place the new photos", "This page only – snap photos to the grid", "Whole report – condense pages, add Re-Inspection labels", "Whole report – expand condensed pages", "Switch to standard tools...", "Set up this Mac (Desktop icon, Dock, hotkeys)..."}

on app_main(edir)
	my reset_state()
	set from_menu to true
	if edir is not "" then set engine_dir to edir
	-- first launch on this Mac: offer the one-time setup
	if not my setup_done() then my setup_mac(true)
	set theDoc to my pick_document()
	set report_folder to my folder_of(theDoc)
	set M to my detect_mode(theDoc)
	set view_mode to "standard"
	if (mode of M) is "reinspection" then set view_mode to "reinspection"
	repeat
		tell application "Keynote" to set dname to name of theDoc
		set p to "Report: " & dname & return & "Type: " & (my mode_name(mode of M)) & " (" & (why of M) & ")"
		if (warn of M) is not "" then set p to p & return & return & "Note: " & (warn of M)
		try
			set p to p & return & return & "\"This page only\" works on slide " & (my shown_number(theDoc, my current_slide_index(theDoc))) & ", the one showing in Keynote."
		end try
		if view_mode is "reinspection" then
			set items_ to RE_ITEMS
			set p to p & return & "Re-inspection tools: photos from the original report keep their places and numbers."
			if (my job_value("Reinspection Expanded")) is "false" then set p to p & return & "This report hasn't been expanded yet: run Whole report – expand condensed pages first."
		else
			set items_ to STD_ITEMS
		end if
		set pick to choose from list items_ with title "BEAR Keynote Tools 3.0" with prompt p default items {item 1 of items_} OK button name "Run" cancel button name "Close"
		if pick is false then return
		set pick to item 1 of pick
		if pick is "Switch to re-inspection tools..." then
			set view_mode to "reinspection"
		else if pick is "Switch to standard tools..." then
			set view_mode to "standard"
		else if pick starts with "Set up this Mac" then
			my setup_mac(false)
		else
			set summary to my run_item(pick, theDoc)
			if summary is not "" then my finish(summary)
			return
		end if
	end repeat
end app_main

on reset_state()
	set run_notes to {}
	set label_style to missing value
	set arrow_dir to ""
	set report_folder to ""
	set arg_slide to 0
	if engine_dir is "" then
		try
			set engine_dir to do shell script "dirname " & quoted form of (POSIX path of (path to me))
		end try
	end if
end reset_state

on pick_document()
	tell application "Keynote"
		set n to count of documents
		if n is 0 then
			set f to choose file with prompt "Choose the Keynote report to work on:" of type {"com.apple.iwork.keynote.key", "com.apple.iwork.keynote.sffkey", "key"}
			return open f
		end if
		if n is 1 then return front document
		set names to name of every document
	end tell
	set pick to choose from list names with title "BEAR Keynote Tools 3.0" with prompt "Several reports are open. Which one?" default items {item 1 of names} OK button name "Choose"
	if pick is false then error number -128
	tell application "Keynote" to return first document whose name is (item 1 of pick)
end pick_document

on run_item(pick, theDoc)
	if pick is "Whole report – organize, standard photo order" then return my program_organize_all(theDoc, false)
	if pick is "Whole report – organize, keep my manual photo order" then return my program_organize_all(theDoc, true)
	if pick is "This page only – organize, standard photo order" then return my program_fix_slide(theDoc, false, true)
	if pick is "This page only – organize, keep my manual photo order" then return my program_fix_slide(theDoc, true, false)
	if pick is "Whole report – condense pages" then
		if not my ready_to_type(theDoc) then return ""
		return my program_condense(theDoc)
	end if
	if pick is "Whole report – place the new photos" then return my program_reinsp_all(theDoc)
	if pick is "This page only – place the new photos" then return my program_reinsp_slide(theDoc, "new")
	if pick is "This page only – snap photos to the grid" then return my program_reinsp_slide(theDoc, "snap")
	if pick is "Whole report – condense pages, add Re-Inspection labels" then
		if not my ready_to_type(theDoc) then return ""
		return my program_reinsp_condense(theDoc)
	end if
	if pick is "Whole report – expand condensed pages" then return my program_expand(theDoc)
	return ""
end run_item

-- Condense moves pages with copy and paste, which needs Accessibility
-- permission and Keynote left alone while it runs.
on ready_to_type(theDoc)
	set ok to false
	try
		tell application "System Events" to set ok to UI elements enabled
	end try
	if not ok then
		set ans to button returned of (display dialog "Condense moves pages with copy and paste, so BEAR Keynote Tools needs Accessibility permission." & return & return & "In System Settings > Privacy & Security > Accessibility, turn on BEAR Keynote Tools, then run Condense again." buttons {"Cancel", "Open System Settings"} default button "Open System Settings" with title "BEAR Keynote Tools 3.0" with icon caution)
		if ans is "Open System Settings" then open location "x-apple.systempreferences:com.apple.preference.security?Privacy_Accessibility"
		return false
	end if
	-- a heads-up that starts Condense by itself after 3 seconds (Cancel still stops it)
	try
		display dialog "Condense uses copy and paste in Keynote. It takes a minute or two: please don't type or click until it says it's done." & return & return & "Starting in 3 seconds..." buttons {"Cancel", "Start now"} default button "Start now" cancel button "Cancel" with title "BEAR Keynote Tools 3.0" giving up after 3
	on error number -128
		return false
	end try
	return true
end ready_to_type

-- =====================================================
-- FRONT PAGES (Program 5, and the start of Program 1)
-- =====================================================
on front_pages(theDoc)
	try
		my do_cover(theDoc)
	on error errMsg
		my add_note("Cover: " & errMsg)
	end try
	try
		my do_intro(theDoc)
	on error errMsg
		my add_note("Intro page: " & errMsg)
	end try
	try
		my do_conclusion(theDoc)
	on error errMsg
		my add_note("Conclusion page: " & errMsg)
	end try
end front_pages

on find_slide_with_text(theDoc, needle, max_slide)
	tell application "Keynote" to set nslides to count of slides of theDoc
	if max_slide > nslides then set max_slide to nslides
	repeat with i from 1 to max_slide
		tell application "Keynote" to set sk to skipped of slide i of theDoc
		if not sk then
			repeat with r in my read_slide_texts(theDoc, i)
				set r to contents of r
				if (txt of r) contains needle and my overlaps_page(x of r, y of r, w of r, h of r) then return i
			end repeat
		end if
	end repeat
	return 0
end find_slide_with_text

-- ---------- Cover ----------
-- The photo the inspector dropped in the frame is replaced by its full
-- resolution original from inside the report, centre-cropped to 727 x 421,
-- with no border. The "Edit Mask" note is deleted.
property COVER_SH : "set -e
key=\"$1\"; name=\"$2\"; out=\"$3\"
stem=\"${name%.*}\"; ext=\"${name##*.}\"
tmp=$(mktemp -d /tmp/kt3cover.XXXXXX)
pick() { awk -v s=\"$stem-\" -v e=\".$ext\" 'BEGIN{e=tolower(e)} { n=$0; sub(/^.*\\//,\"\",n); if (index(n,s)==1 && index(n,\"-small-\")==0 && tolower(substr(n,length(n)-length(e)+1))==e) print $0 }' | tail -1; }
if [ -d \"$key\" ]; then
  f=$(ls \"$key/Data\" | pick); [ -n \"$f\" ] && cp \"$key/Data/$f\" \"$tmp/orig.$ext\"
else
  f=$(unzip -Z1 \"$key\" | pick); [ -n \"$f\" ] && unzip -p \"$key\" \"$f\" > \"$tmp/orig.$ext\"
fi
[ -s \"$tmp/orig.$ext\" ] || { echo NOTFOUND; exit 0; }
sips -s format jpeg \"$tmp/orig.$ext\" --out \"$tmp/a.jpg\" >/dev/null
o=$(sips -g orientation \"$tmp/a.jpg\" | awk '/orientation/{print $2}')
case \"$o\" in 6) sips -r 90 \"$tmp/a.jpg\" >/dev/null;; 8) sips -r 270 \"$tmp/a.jpg\" >/dev/null;; 3) sips -r 180 \"$tmp/a.jpg\" >/dev/null;; esac
W=$(sips -g pixelWidth \"$tmp/a.jpg\" | awk '/pixelWidth/{print $2}')
H=$(sips -g pixelHeight \"$tmp/a.jpg\" | awk '/pixelHeight/{print $2}')
if [ $((W*421)) -gt $((H*727)) ]; then CW=$((H*727/421)); CH=$H; else CW=$W; CH=$((W*421/727)); fi
sips -c $CH $CW \"$tmp/a.jpg\" --out \"$tmp/c.jpg\" >/dev/null
if [ $CW -gt 2181 ]; then sips --resampleWidth 2181 \"$tmp/c.jpg\" >/dev/null; fi
cp \"$tmp/c.jpg\" \"$out\"
rm -rf \"$tmp\"
echo OK"

on do_cover(theDoc)
	set i to my find_slide_with_text(theDoc, "INSPECTION REPORT", 3)
	if i is 0 then error "couldn't find the cover page."
	set S to my read_slide(theDoc, i)
	-- the frame: the 727 x 421 box on the page (a shape in V2)
	set fx to 21
	set fy to 302
	set frame_idx to 0
	tell application "Keynote"
		tell slide i of theDoc
			set nsh to count of shapes
			if nsh > 0 then
				set sps to position of every shape
				set sws to width of every shape
				set shs to height of every shape
			end if
		end tell
	end tell
	repeat with k from 1 to nsh
		if my near(item k of sws, COVER_W, 6) and my near(item k of shs, COVER_H, 6) then
			set frame_idx to k
			set fx to item 1 of (item k of sps)
			set fy to item 2 of (item k of sps)
		end if
	end repeat
	-- the photo: an image whose centre is inside the frame
	set photo to missing value
	set done_already to false
	repeat with r in (ilist of S)
		set r to contents of r
		set cx to (x of r) + (w of r) / 2
		set cy to (y of r) + (h of r) / 2
		if cx > fx and cx < fx + COVER_W and cy > fy and cy < fy + COVER_H and (w of r) >= 50 then
			if my near(w of r, COVER_W, 2) and my near(h of r, COVER_H, 2) and my near(x of r, fx, 2) and my near(y of r, fy, 2) then
				set done_already to true
			else
				set photo to r
			end if
		end if
	end repeat
	if photo is missing value then
		if not done_already then my add_note("Cover: no photo in the cover frame yet, so it was left as is.")
		return
	end if
	if (fname of photo) is "" then error "couldn't read the photo's file name."
	-- the original lives inside the saved report file
	tell application "Keynote"
		save theDoc
		set kp to POSIX path of ((file of theDoc) as alias)
	end tell
	if kp ends with "/" then set kp to text 1 thru -2 of kp
	set out_dir to do shell script "mktemp -d /tmp/kt3cover.XXXXXX"
	set outp to out_dir & "/Cover photo.jpg"
	set res to do shell script "/bin/sh -c " & quoted form of COVER_SH & " kt3 " & quoted form of kp & " " & quoted form of (fname of photo) & " " & quoted form of outp
	if res does not end with "OK" then
		my add_note("Cover: couldn't find the original of " & (fname of photo) & " inside the report, so the cover was left as is.")
		return
	end if
	tell application "Keynote"
		tell slide i of theDoc
			set ni to make new image with properties {file:(POSIX file outp)}
			set height of ni to COVER_H
			set width of ni to COVER_W
			set position of ni to {fx, fy}
			delete image (idx of photo)
			if frame_idx > 0 then delete shape frame_idx
		end tell
	end tell
	do shell script "rm -rf " & quoted form of out_dir
	-- the "Edit Mask -> Size: 727 x 421" note
	set dels to {}
	repeat with r in my read_slide_texts(theDoc, i)
		set r to contents of r
		if (txt of r) contains "Edit Mask" and my overlaps_page(x of r, y of r, w of r, h of r) then set end of dels to (idx of r)
	end repeat
	my delete_items(theDoc, i, "text item", dels)
end do_cover

-- ---------- Intro page ----------
on replace_xx(theDoc, i, k, txt, marker, new_val)
	-- marker is the text just before "XX", e.g. "Dear "
	set o to offset of (marker & "XX") in txt
	if o is 0 then return false
	set p to o + (length of marker)
	tell application "Keynote"
		tell text item k of slide i of theDoc
			-- the template's "XX" is bold: the name or year takes the font of
			-- the text just before it, to match the rest of the paragraph
			set f to font of character (p - 1) of object text
			set character p of object text to new_val
			delete character (p + (length of new_val)) of object text
			try
				set font of characters p thru (p + (length of new_val) - 1) of object text to f
			end try
		end tell
	end tell
	return true
end replace_xx

on do_intro(theDoc)
	set i to my find_slide_with_text(theDoc, "Dear ", 6)
	if i is 0 then error "couldn't find the intro page (the \"Dear ...\" letter)."
	set first_name to my job_value("First Name")
	set year_built to my job_value("Year Built")
	if report_folder is "" or (first_name is "" and year_built is "") then
		my add_note("Intro page: no prep file (_bear/inspection.json) in the report's folder, so \"Dear XX\" and the year were left for you.")
	end if
	-- fill "Dear XX" and "built in XX"
	repeat with r in my read_slide_texts(theDoc, i)
		set r to contents of r
		if my overlaps_page(x of r, y of r, w of r, h of r) then
			if first_name is not "" and (txt of r) contains "Dear XX" then my replace_xx(theDoc, i, idx of r, txt of r, "Dear ", first_name)
			if year_built is not "" and (txt of r) contains "built in XX" then my replace_xx(theDoc, i, idx of r, txt of r, "built in ", year_built)
		end if
	end repeat
	-- prep's loose year cue box ("1990")
	if year_built is not "" then
		set dels to {}
		repeat with r in my read_slide_texts(theDoc, i)
			set r to contents of r
			if my trim(txt of r) is year_built and (w of r) < 150 and my overlaps_page(x of r, y of r, w of r, h of r) then set end of dels to (idx of r)
		end repeat
		my delete_items(theDoc, i, "text item", dels)
	end if
	my intro_spacing(theDoc, i)
end do_intro

-- bear-report's rules: the letter 18 pt under the attachments list (both
-- columns), the description 15 pt under the letter, both centred. Only if
-- the description would run past the page number (980) does the gap above
-- the letter close, down to 8 pt.
on intro_spacing(theDoc, i)
	set tlist to my read_slide_texts(theDoc, i)
	set b3 to missing value
	repeat with r in tlist
		set r to contents of r
		if (txt of r) contains "(1) Glossary" and my overlaps_page(x of r, y of r, w of r, h of r) then set b3 to r
	end repeat
	if b3 is missing value then error "couldn't find the attachments list."
	set top to (y of b3) + (h of b3)
	repeat with r in tlist
		set r to contents of r
		if (idx of r) is not (idx of b3) and (x of r) > (x of b3) + 20 and (y of r) > (y of b3) - 20 and (y of r) < (y of b3) + (h of b3) then
			set t to my trim(txt of r)
			if t starts with "(" and my overlaps_page(x of r, y of r, w of r, h of r) then
				if (y of r) + (h of r) > top then set top to (y of r) + (h of r)
			end if
		end if
	end repeat
	-- the full-width boxes under the list, top to bottom
	set keyed to {}
	repeat with r in tlist
		set r to contents of r
		if (w of r) >= 600 and (y of r) > (y of b3) + (h of b3) - 5 and my overlaps_page(x of r, y of r, w of r, h of r) and not my is_page_number(r) then
			set end of keyed to {key:(y of r), r:r}
		end if
	end repeat
	set chain to my sort_by_key(keyed)
	if (count of chain) is 0 then return
	set gaps to {INTRO_LETTER_GAP}
	repeat ((count of chain) - 1) times
		set end of gaps to INTRO_DESC_GAP
	end repeat
	set total to top
	repeat with k from 1 to count of chain
		set total to total + (item k of gaps) + (h of (r of (item k of chain)))
	end repeat
	if total > INTRO_BOTTOM then
		set squeeze to total - INTRO_BOTTOM
		if squeeze > (INTRO_LETTER_GAP - INTRO_MIN_GAP) then set squeeze to (INTRO_LETTER_GAP - INTRO_MIN_GAP)
		set item 1 of gaps to INTRO_LETTER_GAP - squeeze
		set total to total - squeeze
	end if
	set y to top
	repeat with k from 1 to count of chain
		set r to r of (item k of chain)
		set y to y + (item k of gaps)
		set nx to round ((SLIDE_W - (w of r)) / 2)
		tell application "Keynote" to set position of text item (idx of r) of slide i of theDoc to {nx, round y}
		set y to y + (h of r)
	end repeat
	if total > INTRO_DESC_MAX then
		my add_note("Intro page: the description runs " & (round (total - INTRO_BOTTOM)) & " pt past the page number even with the letter moved up. Shorten the letter or the description.")
	end if
end intro_spacing

-- ---------- Conclusion page ----------
on do_conclusion(theDoc)
	tell application "Keynote" to set nslides to count of slides of theDoc
	set i to 0
	repeat with k from 1 to nslides
		tell application "Keynote" to set sk to skipped of slide k of theDoc
		if not sk then
			if (my slide_title_text(theDoc, k)) starts with "Conclusion" then
				set i to k
				exit repeat
			end if
		end if
	end repeat
	if i is 0 then error "couldn't find a visible conclusion page."
	set tlist to my read_slide_texts(theDoc, i)
	-- the yellow "DS REPORT" / "N8 REPORT" label on the visible page
	set dels to {}
	set header to missing value
	set main_rec to missing value
	set home_rec to missing value
	repeat with r in tlist
		set r to contents of r
		set t to my trim(txt of r)
		if my overlaps_page(x of r, y of r, w of r, h of r) then
			if t ends with " REPORT" and (length of t) <= 14 and not my has_lowercase(t) then
				set end of dels to (idx of r)
			else if t is "HOMEOWNER CONCLUSION" then
				set header to r
			else if t starts with "Conclusion" then
				if (y of r) < 300 then
					if main_rec is missing value then set main_rec to r
				else if (y of r) > 600 then
					set home_rec to r
				end if
			end if
		end if
	end repeat
	-- homeowner conclusion: swapped in for homeowners, moved off the page otherwise
	if home_rec is not missing value then
		set ctype to my job_value("Client Type")
		if ctype is "" then
			my add_note("Conclusion page: no client type in the prep file, so the HOMEOWNER CONCLUSION block was left where it is (it prints at the bottom).")
		else if ctype is "Homeowner" and main_rec is not missing value then
			set delta to (h of home_rec) - (h of main_rec)
			tell application "Keynote"
				tell slide i of theDoc
					set position of text item (idx of main_rec) to {SLIDE_W + 72, 1600}
					set width of text item (idx of home_rec) to (w of main_rec)
					set position of text item (idx of home_rec) to {x of main_rec, y of main_rec}
				end tell
			end tell
			if delta > 0 then my shift_below(theDoc, i, (y of main_rec) + (h of main_rec) - 2, delta, {idx of home_rec, idx of main_rec})
			if header is not missing value then set end of dels to (idx of header)
		else
			tell application "Keynote"
				tell slide i of theDoc
					set position of text item (idx of home_rec) to {SLIDE_W + 72, 1800}
					if header is not missing value then set position of text item (idx of header) to {SLIDE_W + 72, 1750}
				end tell
			end tell
		end if
	end if
	my delete_items(theDoc, i, "text item", dels)
end do_conclusion

-- Move everything on the page that starts below y_from down by dy
-- (text items in skip_text_idxs and the page number stay put).
on shift_below(theDoc, i, y_from, dy, skip_text_idxs)
	tell application "Keynote"
		tell slide i of theDoc
			set tps to position of every text item
			set tws to width of every text item
			repeat with k from 1 to count of tps
				set p to item k of tps
				if (item 2 of p) >= y_from and (item 2 of p) < SLIDE_H and (item 1 of p) < SLIDE_W and skip_text_idxs does not contain k then
					if not ((item 1 of p) > 700 and (item 2 of p) > 950 and (item k of tws) < 60) then
						set position of text item k to {item 1 of p, (item 2 of p) + dy}
					end if
				end if
			end repeat
			repeat with cls in {"image", "group", "shape"}
				try
					if (contents of cls) is "image" then
						set ps to position of every image
						repeat with k from 1 to count of ps
							set p to item k of ps
							if (item 2 of p) >= y_from and (item 2 of p) < SLIDE_H and (item 1 of p) < SLIDE_W then set position of image k to {item 1 of p, (item 2 of p) + dy}
						end repeat
					else if (contents of cls) is "group" then
						set ps to position of every group
						repeat with k from 1 to count of ps
							set p to item k of ps
							if (item 2 of p) >= y_from and (item 2 of p) < SLIDE_H and (item 1 of p) < SLIDE_W then set position of group k to {item 1 of p, (item 2 of p) + dy}
						end repeat
					else
						set ps to position of every shape
						repeat with k from 1 to count of ps
							set p to item k of ps
							if (item 2 of p) >= y_from and (item 2 of p) < SLIDE_H and (item 1 of p) < SLIDE_W and not ((item 1 of p) > 700 and (item 2 of p) > 950) then set position of shape k to {item 1 of p, (item 2 of p) + dy}
						end repeat
					end if
				end try
			end repeat
		end tell
	end tell
end shift_below
