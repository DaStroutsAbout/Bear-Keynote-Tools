-- ============================================================
-- KEYNOTE TOOLS 3.0  (BEAR Engineering, V2 report template)
-- ============================================================
-- Replaces Keynote Tools 2.2 for the V2 template. Same menu, plus
-- "5 - Front Pages". Everything is found by what it is (title text,
-- size, style, position), never by slide number.
--
-- What changed from 2.2:
--  * Works on every visible "Observed Condition..." page. Regional
--    Data pages, floor plans and every other page are left alone.
--  * Item Image labels are made from scratch (no copy/paste), numbered
--    by position and continuing across cont'd pages.
--  * Page labels (the large all-caps keyword labels at the bottom of a
--    template page) are deleted wherever they sit.
--  * On the seismic page, the CGS zone labels are moved off the page
--    (beside the slide) instead of being left under the body text.
--  * Cont'd pages are made with Keynote's own "duplicate slide", so
--    Organize needs no clipboard and no keystrokes.
--  * Organize All Slides also does the front pages: cover photo
--    (727 x 421, centre crop), intro page (Dear <first name>, year
--    built, spacing) and the conclusion page (XX REPORT label,
--    homeowner conclusion). Client details come from the prep file
--    in the inspection folder (_bear/inspection.json or job.json).
--  * Condense only merges Observed Condition pages, and stops instead
--    of deleting a page if the paste did not land.
--  * Can be started without the menu (for hotkeys):
--      osascript "Keynote Tools 3.0.scpt" organize-all
--    Programs: organize-all, fix-slide, fix-slide-keep, condense,
--    front-pages (or 1-5). Without an argument the menu is shown.
--    fix-slide / fix-slide-keep take an optional slide position in the
--    file, skipped slides included (default: the slide showing in Keynote).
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

property program_options : {"1 - Organize All Slides (with arrows)", "2 - Fix One Slide (reset photo order, with arrows)", "3 - Fix One Slide (keep photo order, no arrows)", "4 - Condense Slides", "5 - Front Pages (cover, intro, conclusion)"}
property program_keys : {"organize-all", "fix-slide", "fix-slide-keep", "condense", "front-pages"}

property label_style : missing value
property arrow_dir : ""
property run_notes : {}
property from_menu : true
property report_folder : ""
property arg_slide : 0

-- =====================================================
-- ENTRY POINT
-- =====================================================
on run argv
	set run_notes to {}
	set label_style to missing value
	set arrow_dir to ""
	set report_folder to ""
	set from_menu to true
	set choice_num to 0
	set arg1 to ""
	set arg_slide to 0
	try
		if class of argv is list then
			if (count of argv) > 0 then set arg1 to (item 1 of argv) as text
			if (count of argv) > 1 then set arg_slide to (item 2 of argv) as integer
		end if
	end try
	if arg1 is not "" then
		set from_menu to false
		repeat with k from 1 to count of program_keys
			if arg1 is (item k of program_keys) or arg1 is (k as text) then set choice_num to k
		end repeat
		if choice_num is 0 then error "Keynote Tools 3.0: unknown program \"" & arg1 & "\"."
	else
		set picked to (choose from list program_options with prompt "Keynote Tools 3.0 - which program?" default items {item 1 of program_options})
		if picked is false then return
		repeat with k from 1 to count of program_options
			if (item 1 of picked) is (item k of program_options) then set choice_num to k
		end repeat
	end if

	set theDoc to my get_document()
	set report_folder to my folder_of(theDoc)
	set summary to ""
	if choice_num is 1 then
		set summary to my program_organize_all(theDoc)
	else if choice_num is 2 then
		set summary to my program_fix_slide(theDoc, false, true)
	else if choice_num is 3 then
		set summary to my program_fix_slide(theDoc, true, false)
	else if choice_num is 4 then
		set summary to my program_condense(theDoc)
	else if choice_num is 5 then
		my front_pages(theDoc)
		set summary to "Front pages done."
	end if
	my finish(summary)
end run

on finish(summary)
	set msg to summary
	if (count of run_notes) > 0 then
		set msg to msg & return & return & "Notes:"
		repeat with n in run_notes
			set msg to msg & return & "- " & (contents of n)
		end repeat
	end if
	if from_menu then
		tell application "Keynote" to display dialog msg buttons {"OK"} default button "OK" with title "Keynote Tools 3.0"
	else
		display notification summary with title "Keynote Tools 3.0"
		return msg
	end if
end finish

on add_note(t)
	set end of run_notes to t
end add_note

on get_document()
	tell application "Keynote"
		if (count of documents) is 0 then
			if from_menu then
				set f to choose file with prompt "Select the Keynote report:" of type {"key"}
				return open f
			end if
			error "No Keynote report is open."
		end if
		set d to front document
		if from_menu then
			set ans to button returned of (display dialog "Detected open file: " & (name of d) & return & "Use this file?" buttons {"Choose Different File", "Use This File"} default button "Use This File")
			if ans is "Choose Different File" then
				set f to choose file with prompt "Select the Keynote report:" of type {"key"}
				set d to open f
			end if
		end if
		return d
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

-- Client details written by prep into the inspection folder.
-- job.json (standalone BEAR Prep) wins over _bear/inspection.json (bear-prep skill).
on job_value(k)
	if report_folder is "" then return ""
	repeat with f in {report_folder & "/job.json", report_folder & "/_bear/job.json", report_folder & "/_bear/inspection.json"}
		set f to contents of f
		if my file_exists(f) then
			try
				set v to do shell script "plutil -extract " & quoted form of k & " raw -o - " & quoted form of f
				return my trim(v)
			end try
		end if
	end repeat
	return ""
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

-- Floor elevation map (668 x 411, per Nate)
on is_map_size(w, h)
	return (w >= 666 and w <= 670 and h >= 409 and h <= 413)
end is_map_size

on image_type(w, h, fn)
	if w <= 150 and h <= 150 then
		if fn contains "arrow" then return "arrow"
		return "other"
	end if
	if w < 200 or h < 200 then return "other"
	if my is_map_size(w, h) then return "map"
	if (my near(w, 434, 2) and my near(h, 267, 2)) or (my near(w, 267, 2) and my near(h, 434, 2)) then return "wide"
	if (my near(w, 333, 2) and my near(h, 250, 2)) or (my near(w, 250, 2) and my near(h, 333, 2)) then return "land"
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
	set cands to {}
	if report_folder is not "" then set end of cands to report_folder & "/Arrows"
	try
		set me_path to POSIX path of (path to me)
		set end of cands to (do shell script "dirname " & quoted form of me_path) & "/Arrows"
	end try
	repeat with c in cands
		if my file_exists((contents of c) & "/red_arrow_horiz.png") then
			set arrow_dir to contents of c
			return
		end if
	end repeat
	my add_note("No Arrows folder found next to the report or this script, so no arrows were placed.")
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
	tell application "Keynote"
		set cs to current slide of theDoc
		set n to count of slides of theDoc
		repeat with k from 1 to n
			if (slide k of theDoc) is cs then return k
		end repeat
		return slide number of cs
	end tell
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
on program_organize_all(theDoc)
	my init_arrows(theDoc)
	my front_pages(theDoc)
	set n_pages to 0
	set n_added to 0
	set i to 1
	repeat
		tell application "Keynote" to set nslides to count of slides of theDoc
		if i > nslides then exit repeat
		set add to 0
		if my is_condition_slide(theDoc, i) then
			try
				set add to my organize_slide(theDoc, i, false, true, my start_number(theDoc, i))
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
on program_condense(theDoc)
	set section_offset to 0
	set merged to 0
	set i to 1
	set prev_i to 0
	repeat
		tell application "Keynote" to set nslides to count of slides of theDoc
		if i > nslides then exit repeat
		tell application "Keynote" to set sk to skipped of slide i of theDoc
		if sk then
			set i to i + 1
		else if not my is_condition_title(my slide_title_text(theDoc, i)) then
			set prev_i to 0
			set i to i + 1
		else if prev_i is 0 then
			set prev_i to i
			set i to i + 1
		else
			set B to my content_bounds(theDoc, i)
			set did_merge to false
			if (item 1 of B) then
				set cur_top to item 2 of B
				set cur_bottom to item 3 of B
				set prevB to my content_bounds(theDoc, prev_i)
				set target_top to (item 3 of prevB) + section_offset
				if target_top + (cur_bottom - cur_top) <= 1000 then
					my merge_into(theDoc, i, prev_i, target_top - cur_top)
					set did_merge to true
					set merged to merged + 1
				end if
			end if
			if not did_merge then
				set prev_i to i
				set i to i + 1
			end if
		end if
	end repeat
	return "Condensed: " & merged & " page(s) merged into the page before."
end program_condense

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
		if not (x > 700 and y > 950 and ww < 60) then
			if my overlaps_page(x, y, ww, hh) and y > 50 then
				if y < top then set top to y
				if (y + hh) > bottom then set bottom to (y + hh)
				set has to true
			end if
		end if
	end repeat
	return {has, top, bottom}
end content_bounds

on count_items(theDoc, i)
	tell application "Keynote" to return count of iwork items of slide i of theDoc
end count_items

on merge_into(theDoc, i, prev_i, shift_y)
	-- off-page items and the page number stay behind (deleted with the page)
	tell application "Keynote"
		tell slide i of theDoc
			repeat with k from (count of iwork items) to 1 by -1
				try
					set itm to iwork item k
					set p to position of itm
					set ww to width of itm
					set hh to height of itm
					set x to item 1 of p
					set y to item 2 of p
					if (x > 700 and y > 950 and ww < 60) or not my overlaps_page(x, y, ww, hh) or y <= 50 then
						delete itm
					else
						set position of itm to {x, y + shift_y}
					end if
				end try
			end repeat
		end tell
	end tell
	set n_moving to my count_items(theDoc, i)
	set n_before to my count_items(theDoc, prev_i)
	if n_moving is 0 then
		tell application "Keynote" to delete slide i of theDoc
		return
	end if
	tell application "Keynote"
		activate
		set current slide of theDoc to slide i of theDoc
	end tell
	delay 0.3
	tell application "System Events"
		keystroke "a" using command down
		delay 0.2
		keystroke "c" using command down
		delay 0.3
	end tell
	tell application "Keynote"
		activate
		set current slide of theDoc to slide prev_i of theDoc
	end tell
	delay 0.3
	tell application "System Events" to keystroke "v" using command down
	-- wait until the paste lands (up to ~5 s)
	set landed to false
	repeat 25 times
		delay 0.2
		if (my count_items(theDoc, prev_i)) >= n_before + n_moving then
			set landed to true
			exit repeat
		end if
	end repeat
	if not landed then
		set a_n to my shown_number(theDoc, i)
		set b_n to my shown_number(theDoc, prev_i)
		error "Condense stopped at slide " & a_n & ": the paste onto slide " & b_n & " didn't land, so slide " & a_n & " was kept. Check slide " & b_n & " and run Condense again."
	end if
	tell application "Keynote" to delete slide i of theDoc
end merge_into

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
			set character p of object text to new_val
			delete character (p + (length of new_val)) of object text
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
