-- ============================================================
-- RE-INSPECTION TOOLS v1.3 (Re-Inspection Tools 2.3)
-- ============================================================
-- v1.3 (Dec 11, 2026): works on reports made with older templates.
--   Photo, wide-photo, landscape and map sizes are recognized with a
--   tolerance and by shape instead of exact sizes (any photo at least
--   140 x 140; a wide photo 400-600 wide; a map any full-width image);
--   Organize Entire Report only touches visible "Observed Condition"
--   pages (never Regional Data, Underlying Geology, floor plan or other
--   pages); page titles are found by position on the page, not the
--   first text near the top; page keyword labels must be all caps;
--   arrows are found next to the report, else in the PRIMARY starter
--   folder in Dropbox, else the TEMPLATE folder on the Desktop, else
--   next to this script.
-- Bundles four tools used during re-inspection report preparation:
--   1 - Expand Slides: splits condensed slides back to one block per page
--   2 - Organize Entire Report (Re-Inspection): runs the re-inspection
--       organizer across all detected content slides
--   3 - Organize Current Slide (Re-Inspection): runs the re-inspection
--       organizer on the currently visible slide only
--   4 - Snap Photos to Grid: snaps photos to nearest grid position on
--       the current slide, no reordering, no arrows
--   5 - Condense Slides: merges adjacent content onto the same page
-- v1.2: Floor elevation map is now 668x411. Programs 2-4 place it
--   last, at grid slot 1 or 4 (full width, two rows), label it at
--   x=50 / y=map top+417 in the normal Item Image sequence, and put
--   body text below it. Condense leaves 10 pt more space between
--   sections (section_offset). Fixed fresh template overflow numbering
--   (cont'd slide repeated the last label number).
-- ============================================================

set scriptProcess to name of current application
set program_options to {"1 - Expand Slides", "2 - Organize Entire Report (Re-Inspection)", "3 - Organize Current Slide (Re-Inspection)", "4 - Snap Photos to Grid", "5 - Condense Slides"}
set program_result to (choose from list program_options with prompt "Which program would you like to run?" default items {"1 - Expand Slides"})
if program_result is false then return
set program_choice to item 1 of program_result

-- Floor elevation map (668x411, per Nate). It spans the full grid width
-- and two rows, and can only start at the first slot of a row
-- (map_valid_slots, set with each grid). Its Item Image label sits at
-- x=50, y=map top + 417. Small size tolerance in case Keynote reports
-- fractional sizes after a resize.
on is_map_size(w, h)
	-- the 668 x 411 floor elevation map, or any full-width image
	-- (older templates used other map sizes)
	if (w ≥ 664 and w ≤ 672 and h ≥ 407 and h ≤ 415) then return true
	return (w ≥ 600 and h ≥ 140)
end is_map_size

on near_size(w, h, bw, bh)
	set t to 4
	if w ≥ (bw - t) and w ≤ (bw + t) and h ≥ (bh - t) and h ≤ (bh + t) then return true
	if w ≥ (bh - t) and w ≤ (bh + t) and h ≥ (bw - t) and h ≤ (bw + t) then return true
	return false
end near_size

-- a photo: anything at least 140 x 140 (arrows, icons and logos are smaller)
on is_photo_size(w, h)
	return (w ≥ 140 and h ≥ 140)
end is_photo_size

-- a wide photo spans two grid columns
on is_wide_size(w, h)
	if my is_map_size(w, h) then return false
	if my near_size(w, h, 434, 267) then return true
	return (w ≥ 400 and w < 600 and h ≥ 140 and h ≤ 330)
end is_wide_size

-- a landscape photo switches the page to the two-column grid
on is_land_size(w, h)
	if my near_size(w, h, 333, 250) then return true
	return (w > h and w ≥ 300 and w < 400 and h ≥ 140)
end is_land_size

-- a page keyword label ("HORIZONTAL CRACKING"): first line all caps
on is_caps_label(t)
	try
		set fl to paragraph 1 of t
	on error
		return false
	end try
	set lows to "abcdefghijklmnopqrstuvwxyz"
	set ups to "ABCDEFGHIJKLMNOPQRSTUVWXYZ"
	set has_up to false
	considering case
		repeat with c in (characters of fl)
			if lows contains (contents of c) then return false
			if ups contains (contents of c) then set has_up to true
		end repeat
	end considering
	return has_up
end is_caps_label

-- the page title: the longest text in the title strip at the top of the page
on find_title_text(theDoc, i)
	set best to ""
	tell application "Keynote"
		tell slide i of theDoc
			set ps to position of every text item
			set ts to object text of every text item
		end tell
	end tell
	repeat with k from 1 to count of ps
		set p to item k of ps
		if (item 2 of p) > -15 and (item 2 of p) < 50 and (item 1 of p) > -5 and (item 1 of p) < 765 then
			set t to (item k of ts) as text
			if (length of t) > (length of best) then set best to t
		end if
	end repeat
	return best
end find_title_text

-- pages the organizer works on: visible Observed Condition pages only
on is_condition_title(t)
	if t does not contain "Observed Condition" then return false
	if t contains "Regional Data" then return false
	return true
end is_condition_title


-- =====================================================
-- PROGRAM 1: EXPAND SLIDES
-- =====================================================
if program_choice is "1 - Expand Slides" then
	
	set theFile to ""
	tell application "Keynote"
		if (count of documents) > 0 then
			set frontName to name of front document
			set useOpen to button returned of (display dialog "Detected open file: " & frontName & return & "Use this file?" buttons {"Choose Different File", "Use This File"} default button "Use This File")
			if useOpen is "Use This File" then
				set theFile to POSIX path of (file of front document as alias)
			end if
		end if
	end tell
	if theFile is "" then
		set theFile to POSIX path of (choose file with prompt "Select the Keynote file:" of type {"key"})
	end if
	
	tell application "Keynote"
		activate
		if not (exists document theFile) then
			set theDoc to open theFile
		else
			set theDoc to document theFile
		end if
	end tell
	
	-- Auto-detect page range using 200x267 property overview photo
	set detected_start to 6
	set detected_end to 20
	tell application "Keynote"
		set skip_states to skipped of every slide of theDoc
		set found_start to false
		repeat with s from 1 to (count of skip_states)
			if item s of skip_states is false then
				tell slide s of theDoc
					repeat with img in (every image)
						set img_w to width of img
						set img_h to height of img
						if my near_size(img_w, img_h, 200, 267) then
							if not found_start then
								set detected_start to s
								set found_start to true
							else
								set detected_end to s
							end if
							exit repeat
						end if
					end repeat
				end tell
			end if
		end repeat
	end tell
	
	set startPage to detected_start
	set endPage to detected_end
	
	tell application "Keynote"
		activate
	end tell
	
	set i to startPage
	set current_end to endPage
	
	repeat while i ≤ current_end
		
		set slide_title to ""
		tell application "Keynote"
			tell slide i of theDoc
				set all_tbs to every text item
				repeat with tb in all_tbs
					try
						set tb_pos to position of tb
						if (item 2 of tb_pos) < 50 then
							set slide_title to object text of tb as text
							exit repeat
						end if
					end try
				end repeat
			end tell
		end tell
		if slide_title contains "Foundation plan showing observed conditions" or slide_title contains "Observed Condition - Concrete cracking/spalling from steel rebar rusting" then
			set i to i + 1
		else
			
			set title_positions to {}
			
			tell application "Keynote"
				tell slide i of theDoc
					set all_tbs to every text item
					repeat with tb in all_tbs
						try
							set tb_pos to position of tb
							set tb_x to item 1 of tb_pos
							set tb_y to item 2 of tb_pos
							set tb_text to object text of tb as text
							set char_count to count of characters of tb_text
							if tb_x ≥ 0 and tb_x ≤ 765 and tb_y ≥ 0 and tb_y ≤ 1000 then
								if not (tb_x > 700 and tb_y > 950) then
									if char_count ≥ 5 and char_count ≤ 200 then
										if tb_text does not contain "Item Image" then
											set end of title_positions to tb_y
										end if
									end if
								end if
							end if
						end try
					end repeat
				end tell
			end tell
			
			set split_y to -1
			if (count of title_positions) ≥ 2 then
				set first_title_y to 9999
				repeat with pos in title_positions
					if pos < first_title_y then set first_title_y to pos
				end repeat
				set second_title_y to 9999
				repeat with pos in title_positions
					if pos > (first_title_y + 100) and pos < second_title_y then
						set second_title_y to pos
					end if
				end repeat
				if second_title_y < 9999 then
					set split_y to second_title_y
				end if
			end if
			
			if split_y > 0 then
				
				set shift_amount to 26 - split_y
				
				tell application "Keynote"
					activate
					set current slide of theDoc to slide i of theDoc
				end tell
				delay 0.2
				tell application "System Events"
					keystroke "a" using command down
					delay 0.1
					keystroke "c" using command down
					delay 0.1
				end tell
				
				tell application "Keynote"
					activate
					set current slide of theDoc to slide i of theDoc
				end tell
				delay 0.3
				tell application "System Events"
					tell process "Keynote"
						click menu item "New Slide" of menu "Slide" of menu bar 1
					end tell
				end tell
				delay 0.3
				tell application "System Events"
					keystroke "a" using command down
					delay 0.1
					key code 51
					delay 0.1
				end tell
				tell application "System Events"
					keystroke "v" using command down
					delay 0.3
				end tell
				
				tell application "Keynote"
					tell slide i of theDoc
						set all_tbs to every text item
						set items_to_delete to {}
						repeat with k from 1 to (count of all_tbs)
							set tb to item k of all_tbs
							try
								set tb_pos to position of tb
								set tb_x to item 1 of tb_pos
								set tb_y to item 2 of tb_pos
								if tb_y ≥ (split_y - 5) and not (tb_x > 700 and tb_y > 950) then
									set end of items_to_delete to tb
								end if
							end try
						end repeat
						repeat with j from (count of items_to_delete) to 1 by -1
							delete item j of items_to_delete
						end repeat
						
						set all_imgs to every image
						set items_to_delete to {}
						repeat with k from 1 to (count of all_imgs)
							set img to item k of all_imgs
							try
								set img_pos to position of img
								set img_y to item 2 of img_pos
								if img_y ≥ (split_y - 5) then
									set end of items_to_delete to img
								end if
							end try
						end repeat
						repeat with j from (count of items_to_delete) to 1 by -1
							delete item j of items_to_delete
						end repeat
						
						set all_shps to every shape
						set items_to_delete to {}
						repeat with k from 1 to (count of all_shps)
							set shp to item k of all_shps
							try
								set shp_pos to position of shp
								set shp_x to item 1 of shp_pos
								set shp_y to item 2 of shp_pos
								if shp_y ≥ (split_y - 5) and not (shp_x > 700 and shp_y > 950) then
									set end of items_to_delete to shp
								end if
							end try
						end repeat
						repeat with j from (count of items_to_delete) to 1 by -1
							delete item j of items_to_delete
						end repeat
					end tell
				end tell
				
				tell application "Keynote"
					tell slide (i + 1) of theDoc
						set all_tbs to every text item
						repeat with k from 1 to (count of all_tbs)
							set tb to item k of all_tbs
							try
								set tb_pos to position of tb
								set tb_x to item 1 of tb_pos
								set tb_y to item 2 of tb_pos
								if tb_x > 700 and tb_y > 950 then
									-- page number, leave alone
								else if tb_x ≥ 0 and tb_x ≤ 765 and tb_y ≥ 0 and tb_y ≤ 1000 then
									if tb_y < (split_y - 5) then
										set position of tb to {-2000, -2000}
									else
										set position of tb to {tb_x, tb_y + shift_amount}
									end if
								end if
							end try
						end repeat
						set all_imgs to every image
						repeat with k from 1 to (count of all_imgs)
							set img to item k of all_imgs
							try
								set img_pos to position of img
								set img_x to item 1 of img_pos
								set img_y to item 2 of img_pos
								if img_x ≥ 0 and img_x ≤ 765 and img_y ≥ 0 and img_y ≤ 1000 then
									if img_y < (split_y - 5) then
										set position of img to {-2000, -2000}
									else
										set position of img to {img_x, img_y + shift_amount}
									end if
								end if
							end try
						end repeat
						set all_shps to every shape
						repeat with k from 1 to (count of all_shps)
							set shp to item k of all_shps
							try
								set shp_pos to position of shp
								set shp_x to item 1 of shp_pos
								set shp_y to item 2 of shp_pos
								if shp_x > 700 and shp_y > 950 then
									-- page number, leave alone
								else if shp_x ≥ 0 and shp_x ≤ 765 and shp_y ≥ 0 and shp_y ≤ 1000 then
									if shp_y < (split_y - 5) then
										set position of shp to {-2000, -2000}
									else
										set position of shp to {shp_x, shp_y + shift_amount}
									end if
								end if
							end try
						end repeat
					end tell
				end tell
				
				set current_end to current_end + 1
				-- Don't increment i — re-check same slide in case of 3+ blocks
			else
				set i to i + 1
			end if
			
		end if
	end repeat
	
	-- === Add re-inspection fields to page 2 ===
	-- Uses copy/paste from an existing text item on slide 2 to inherit formatting.
	-- Keynote does not allow setting font/size/color/alignment on newly created items.
	tell application "Keynote"
		activate
		-- Find a source text item on slide 2 to copy (any existing text item works)
		set p2_source_idx to 0
		tell slide 2 of theDoc
			set p2_tbs to every text item
			repeat with k from 1 to (count of p2_tbs)
				set tb to item k of p2_tbs
				try
					set tb_pos to position of tb
					set tb_x to item 1 of tb_pos
					set tb_y to item 2 of tb_pos
					if tb_x ≥ 0 and tb_x ≤ 765 and tb_y ≥ 0 and tb_y ≤ 1025 then
						set p2_source_idx to k
						exit repeat
					end if
				end try
			end repeat
		end tell
	end tell
	
	if p2_source_idx > 0 then
		-- Create labels text box via copy/paste
		tell application "Keynote"
			activate
			tell slide 2 of theDoc
				set selection of theDoc to {item p2_source_idx of every text item}
			end tell
		end tell
		delay 0.1
		tell application "System Events"
			keystroke "c" using command down
			delay 0.1
			keystroke "v" using command down
			delay 0.1
		end tell
		tell application "Keynote"
			set sel to selection of theDoc
			set tb_labels to item 1 of sel
			set object text of tb_labels to "Re-Inspection Date:

Report Date:"
			set width of tb_labels to 120
			tell object text of tb_labels
				set font of every character to "Helvetica"
				set size of every character to 12
				set color of every character to {65535, 0, 0}
			end tell
			set position of tb_labels to {195, 137}
		end tell
		delay 0.1
		-- Create values text box via copy/paste
		tell application "Keynote"
			activate
			tell slide 2 of theDoc
				set selection of theDoc to {item p2_source_idx of every text item}
			end tell
		end tell
		delay 0.1
		tell application "System Events"
			keystroke "c" using command down
			delay 0.1
			keystroke "v" using command down
			delay 0.1
		end tell
		tell application "Keynote"
			set sel to selection of theDoc
			set tb_values to item 1 of sel
			set object text of tb_values to "tbd

tbd"
			set width of tb_values to 120
			tell object text of tb_values
				set font of every character to "Helvetica"
				set size of every character to 12
				set color of every character to {65535, 0, 0}
			end tell
			set position of tb_values to {314, 137}
		end tell
	end if
	
	-- =====================================================
	-- SHARED: Re-Inspection Organizer logic (Programs 2 and 3)
	-- =====================================================
else if program_choice is "2 - Organize Entire Report (Re-Inspection)" or program_choice is "3 - Organize Current Slide (Re-Inspection)" then
	
	-- File and arrow setup
	set theFile to ""
	tell application "Keynote"
		if (count of documents) > 0 then
			set frontName to name of front document
			set useOpen to button returned of (display dialog "Detected open file: " & frontName & return & "Use this file?" buttons {"Choose Different File", "Use This File"} default button "Use This File")
			if useOpen is "Use This File" then
				set theFile to POSIX path of (file of front document as alias)
			end if
		end if
	end tell
	if theFile is "" then
		set theFile to POSIX path of (choose file with prompt "Select the Keynote file:" of type {"key"})
	end if
	set folderPath to do shell script "dirname " & quoted form of theFile
	-- Arrows folder: next to the report, else the PRIMARY starter folder in
	-- Dropbox (CA Completed Inspections), else the TEMPLATE folder on the
	-- Desktop, else next to this script (re-inspection folders often have none)
	set arrowDir to folderPath & "/Arrows"
	set arrow_candidates to {folderPath & "/Arrows", (POSIX path of (path to home folder)) & "Library/CloudStorage/Dropbox-BEAREngineering/CA Completed Inspections/CA - Insp - Starter Folder - PRIMARY - MAKE A COPY DO NOT EDIT/Arrows", (POSIX path of (path to desktop folder)) & "DS - Insp - TEMPLATE/Arrows"}
	try
		set end of arrow_candidates to (do shell script "dirname " & quoted form of (POSIX path of (path to me))) & "/Arrows"
	end try
	repeat with cand in arrow_candidates
		if (do shell script "test -f " & quoted form of ((contents of cand) & "/red_arrow_horiz.png") & " && echo yes || echo no") is "yes" then
			set arrowDir to contents of cand
			exit repeat
		end if
	end repeat
	set folderPath to do shell script "dirname " & quoted form of arrowDir
	set red_horiz_arrow to POSIX file (folderPath & "/Arrows/red_arrow_horiz.png")
	set blue_horiz_arrow to POSIX file (folderPath & "/Arrows/blue_arrow_horiz.png")
	set red_vert_arrow to POSIX file (folderPath & "/Arrows/red_arrow_vert.png")
	tell application "Keynote"
		activate
		if not (exists document theFile) then
			set theDoc to open theFile
		else
			set theDoc to document theFile
		end if
	end tell
	
	-- Build slide range
	if program_choice is "2 - Organize Entire Report (Re-Inspection)" then
		-- Auto-detect page range using 200x267 property overview photo
		set detected_start to 6
		set detected_end to 20
		tell application "Keynote"
			set skip_states to skipped of every slide of theDoc
			set found_start to false
			repeat with s from 1 to (count of skip_states)
				if item s of skip_states is false then
					tell slide s of theDoc
						repeat with img in (every image)
							set img_w to width of img
							set img_h to height of img
							if my near_size(img_w, img_h, 200, 267) then
								if not found_start then
									set detected_start to s
									set found_start to true
								else
									set detected_end to s
								end if
								exit repeat
							end if
						end repeat
					end tell
				end if
			end repeat
		end tell
		set ri_startPage to detected_start
		set ri_endPage to detected_end
	else
		-- Single slide mode: use currently visible slide
		set detected_slide to 10
		tell application "Keynote"
			try
				set skip_states to skipped of every slide of theDoc
				set visible_num to slide number of current slide of theDoc
				set visible_count to 0
				repeat with s from 1 to (count of skip_states)
					if item s of skip_states is false then
						set visible_count to visible_count + 1
						if visible_count is equal to visible_num then
							set detected_slide to s
							exit repeat
						end if
					end if
				end repeat
			end try
		end tell
		set ri_startPage to detected_slide
		set ri_endPage to detected_slide
	end if
	
	set ri_i to ri_startPage
	set ri_current_end to ri_endPage
	
	repeat while ri_i ≤ ri_current_end
		
		set slideNumber to ri_i
		
		-- Get slide title (longest text in the title strip)
		set slide_title to my find_title_text(theDoc, slideNumber)
		tell application "Keynote" to set slide_hidden to skipped of slide slideNumber of theDoc
		
		-- Skip exempt slides: only visible Observed Condition pages are
		-- organized (regional data, geology, floor plan and the rest are left alone)
		set skip_this to false
		if slide_title contains "Foundation plan showing observed conditions" then set skip_this to true
		if not (my is_condition_title(slide_title)) then set skip_this to true
		if slide_hidden and program_choice is "2 - Organize Entire Report (Re-Inspection)" then set skip_this to true
		if skip_this and program_choice is "3 - Organize Current Slide (Re-Inspection)" then
			display dialog "This slide isn't an Observed Condition page, so nothing was changed." & return & return & "Title: " & slide_title buttons {"OK"} default button "OK"
		end if
		if skip_this then
			set ri_i to ri_i + 1
		else
			
			-- Select arrow type
			if slide_title contains "Observed Condition - Drainage Improvements - Exterior grade/slope" then
				set arrow_file to blue_horiz_arrow
			else if slide_title contains "Observed Condition - Concrete cracking/spalling from steel rebar rusting" then
				set arrow_file to red_vert_arrow
			else
				set arrow_file to red_horiz_arrow
			end if
			
			-- Body text width
			set body_width to 700
			if slide_title contains "Observed Condition - Concrete cracking/spalling from steel rebar rusting" then
				set body_width to 535
			end if
			
			-- Build grid
			set has_landscape to false
			tell application "Keynote"
				tell slide slideNumber of theDoc
					repeat with img in (every image)
						set img_pos to position of img
						set img_x to item 1 of img_pos
						set img_y to item 2 of img_pos
						if img_x ≥ 0 and img_x ≤ 765 and img_y ≥ 0 and img_y ≤ 1025 and (width of img) > 70 and (height of img) > 70 then
							set img_w to width of img
							set img_h to height of img
							if my is_land_size(img_w, img_h) then
								set has_landscape to true
								exit repeat
							end if
						end if
					end repeat
				end tell
			end tell
			if has_landscape then
				set coord_list to {{41, 73}, {394, 73}, {41, 373}, {394, 373}, {41, 673}, {394, 673}}
				set label_coord_list to {{50, 330}, {400, 330}, {50, 630}, {400, 630}, {50, 930}, {400, 930}}
				set map_valid_slots to {1, 3}
				set map_span to 4
				set max_slots to 6
			else
				set coord_list to {{50, 57}, {284, 57}, {518, 57}, {50, 357}, {284, 357}, {518, 357}, {50, 657}, {284, 657}, {518, 657}}
				set label_coord_list to {{50, 330}, {284, 330}, {518, 330}, {50, 630}, {284, 630}, {518, 630}, {50, 930}, {284, 930}, {518, 930}}
				set map_valid_slots to {1, 4}
				set map_span to 6
				set max_slots to 9
			end if
			
			-- Detect slide type (fresh template vs inspector-edited)
			set is_fresh_template to false
			set is_fresh_slide to false
			set page_label_to_delete to missing value
			
			set title_is_red to false
			tell application "Keynote"
				tell slide slideNumber of theDoc
					set all_tbs to every text item
					repeat with tb in all_tbs
						try
							set tb_pos to position of tb
							if (item 2 of tb_pos) < 50 then
								set tb_text to object text of tb as text
								if (count of characters of tb_text) > 0 then
									set title_color to color of character 1 of tb
									set title_r to item 1 of title_color
									set title_g to item 2 of title_color
									set title_b to item 3 of title_color
									if title_r > 50000 and title_g < 10000 and title_b < 10000 then
										set title_is_red to true
									end if
								end if
								exit repeat
							end if
						end try
					end repeat
				end tell
			end tell
			
			set has_bottom_label to false
			tell application "Keynote"
				tell slide slideNumber of theDoc
					set all_tbs to every text item
					repeat with tb in all_tbs
						try
							set tb_pos to position of tb
							set tb_x to item 1 of tb_pos
							set tb_y to item 2 of tb_pos
							if tb_y > 880 and tb_y < 1025 and tb_x ≥ 0 and tb_x ≤ 765 and not (tb_x > 700 and tb_y > 950) then
								set tb_text to object text of tb as text
								set char_count to count of characters of tb_text
								if char_count > 0 then
									if char_count < 100 and tb_text does not contain "Item Image" and my is_caps_label(tb_text) then
										set has_bottom_label to true
										set page_label_to_delete to tb
									end if
								end if
							end if
						end try
					end repeat
				end tell
			end tell
			
			if title_is_red then
				set is_fresh_template to true
			else if page_label_to_delete is not missing value then
				set is_fresh_template to true
			end if
			
			-- Phase 1: Collect, separate, snap, and place photos
			set original_photos to {}
			set new_photos to {}
			set occupied_slots to {}
			set new_photo_slots to {}
			set new_photo_label_coords to {}
			tell application "Keynote"
				activate
				tell slide slideNumber of theDoc
					set all_imgs to every image
					repeat with img in all_imgs
						set img_pos to position of img
						set img_x to item 1 of img_pos
						set img_y to item 2 of img_pos
						set img_w to width of img
						set img_h to height of img
						if img_x ≥ 0 and img_x ≤ 765 and img_y ≥ 0 and img_y ≤ 1025 and my is_photo_size(img_w, img_h) then
							if is_fresh_template then
								set end of new_photos to img
							else
								set is_original to false
								repeat with coord in coord_list
									set cx to item 1 of coord
									set cy to item 2 of coord
									if (img_x - cx) ≥ -10 and (img_x - cx) ≤ 10 and (img_y - cy) ≥ -10 and (img_y - cy) ≤ 10 then
										set is_original to true
										exit repeat
									end if
								end repeat
								if is_original then
									set end of original_photos to img
								else
									set end of new_photos to img
								end if
							end if
						end if
					end repeat
					
					-- Snap originals to nearest grid slot
					repeat with img in original_photos
						set img_pos to position of img
						set img_x to item 1 of img_pos
						set img_y to item 2 of img_pos
						set img_w to width of img
						set img_h to height of img
						set best_dist to 999999
						set best_slot to 1
						set best_coord to item 1 of coord_list
						repeat with slot_num from 1 to (count of coord_list)
							set coord to item slot_num of coord_list
							set dx to img_x - (item 1 of coord)
							set dy to img_y - (item 2 of coord)
							set dist to (dx * dx) + (dy * dy)
							if my is_map_size(img_w, img_h) and not (map_valid_slots contains slot_num) then set dist to 9.99999999E+8
							if dist < best_dist then
								set best_dist to dist
								set best_slot to slot_num
								set best_coord to coord
							end if
						end repeat
						set position of img to best_coord
						set end of occupied_slots to (best_slot as integer)
						if my is_map_size(img_w, img_h) then
							repeat with extra from 1 to (map_span - 1)
								set end of occupied_slots to ((best_slot + extra) as integer)
							end repeat
						else if my is_wide_size(img_w, img_h) then
							set end of occupied_slots to ((best_slot + 1) as integer)
						end if
					end repeat
					
					-- Find free slots
					set free_slots to {}
					repeat with slot_num from 1 to max_slots
						set is_occupied to false
						repeat with occ in occupied_slots
							if (occ as integer) is equal to slot_num then
								set is_occupied to true
								exit repeat
							end if
						end repeat
						if not is_occupied then
							set end of free_slots to slot_num
						end if
					end repeat
					
					-- Place new photos into free slots
					set normal_new to {}
					set wide_new to {}
					set map_new to {}
					repeat with img in new_photos
						set img_w to width of img
						set img_h to height of img
						if my is_map_size(img_w, img_h) then
							set end of map_new to img
						else if my is_wide_size(img_w, img_h) then
							set end of wide_new to img
						else
							set end of normal_new to img
						end if
					end repeat
					set ordered_new to normal_new & wide_new & map_new
					set free_slot_index to 1
					repeat with img in ordered_new
						if free_slot_index > (count of free_slots) then
							set position of img to {800, 1050}
						else
							set img_w to width of img
							set img_h to height of img
							set is_wide to my is_wide_size(img_w, img_h)
							if my is_map_size(img_w, img_h) then
								-- Floor elevation map: needs a row-start slot with its whole span free
								set found_map_slot to false
								repeat while free_slot_index ≤ (count of free_slots) and not found_map_slot
									set candidate to (item free_slot_index of free_slots) as integer
									set span_free to (map_valid_slots contains candidate)
									if span_free then
										repeat with extra from 1 to (map_span - 1)
											if not (free_slots contains (candidate + extra)) then
												set span_free to false
												exit repeat
											end if
										end repeat
									end if
									if span_free then
										set found_map_slot to true
									else
										set free_slot_index to free_slot_index + 1
									end if
								end repeat
								if found_map_slot then
									set target_slot to item free_slot_index of free_slots
									set position of img to item target_slot of coord_list
									set end of new_photo_slots to (target_slot as integer)
									set end of new_photo_label_coords to {50, (item 2 of (item target_slot of coord_list)) + img_h + 6}
									set free_slot_index to free_slot_index + map_span
								else
									set position of img to {800, 1050}
								end if
							else if is_wide and not has_landscape then
								set valid_wide_slots to {1, 2, 4, 5, 7, 8}
								set found_wide_slot to false
								repeat while free_slot_index ≤ (count of free_slots) and not found_wide_slot
									set candidate to item free_slot_index of free_slots
									set is_valid to false
									repeat with vs in valid_wide_slots
										if (vs as integer) is equal to (candidate as integer) then
											set is_valid to true
											exit repeat
										end if
									end repeat
									if is_valid then
										set found_wide_slot to true
									else
										set free_slot_index to free_slot_index + 1
									end if
								end repeat
								if found_wide_slot then
									set target_slot to item free_slot_index of free_slots
									set position of img to item target_slot of coord_list
									set end of new_photo_slots to (target_slot as integer)
									set end of new_photo_label_coords to item target_slot of label_coord_list
									set free_slot_index to free_slot_index + 2
								else
									set position of img to {800, 1050}
								end if
							else
								set target_slot to item free_slot_index of free_slots
								set position of img to item target_slot of coord_list
								set end of new_photo_slots to (target_slot as integer)
								set end of new_photo_label_coords to item target_slot of label_coord_list
								set free_slot_index to free_slot_index + 1
							end if
						end if
					end repeat
					
				end tell
			end tell
			
			-- Fresh template cleanup
			if is_fresh_template then
				tell application "Keynote"
					tell slide slideNumber of theDoc
						if page_label_to_delete is not missing value then
							try
								delete page_label_to_delete
							end try
							set page_label_to_delete to missing value
						end if
						set slot1_coord to item 1 of coord_list
						set slot1_label_coord to item 1 of label_coord_list
						set items_to_delete to {}
						set all_tbs to every text item
						repeat with k from 1 to (count of all_tbs)
							set tb to item k of all_tbs
							try
								set tb_text to object text of tb as text
								set tb_pos to position of tb
								set tb_x to item 1 of tb_pos
								set tb_y to item 2 of tb_pos
								if tb_text contains "Item Image" and (count of characters of tb_text) < 50 then
									if tb_x ≥ 0 and tb_x ≤ 765 and tb_y ≥ 0 and tb_y ≤ 1025 then
										set near_slot1 to false
										set lx to item 1 of slot1_label_coord
										set ly to item 2 of slot1_label_coord
										if (tb_x - lx) ≥ -15 and (tb_x - lx) ≤ 15 and (tb_y - ly) ≥ -15 and (tb_y - ly) ≤ 15 then
											set near_slot1 to true
										end if
										if not near_slot1 then
											set end of items_to_delete to tb
										end if
									end if
								end if
							end try
						end repeat
						repeat with j from (count of items_to_delete) to 1 by -1
							delete item j of items_to_delete
						end repeat
						set all_tbs to every text item
						repeat with tb in all_tbs
							try
								set tb_text to object text of tb as text
								set tb_pos to position of tb
								set tb_x to item 1 of tb_pos
								set tb_y to item 2 of tb_pos
								if tb_text contains "Item Image" and (count of characters of tb_text) < 50 then
									if tb_x ≥ 0 and tb_x ≤ 765 and tb_y ≥ 0 and tb_y ≤ 1025 then
										set object text of tb to "Item Image 1"
										if (count of new_photo_label_coords) > 0 then set position of tb to item 1 of new_photo_label_coords
										exit repeat
									end if
								end if
							end try
						end repeat
					end tell
				end tell
			end if
			
			-- Delete orphaned Item Image labels (no photo above them)
			tell application "Keynote"
				tell slide slideNumber of theDoc
					set all_imgs_snap to every image
					set all_tbs_snap to every text item
					set labels_to_delete to {}
					repeat with k from 1 to (count of all_tbs_snap)
						set tb to item k of all_tbs_snap
						try
							set tb_text to object text of tb as text
							set tb_pos to position of tb
							set tb_x to item 1 of tb_pos
							set tb_y to item 2 of tb_pos
							if tb_text contains "Item Image" and (count of characters of tb_text) < 50 then
								if tb_x ≥ 0 and tb_x ≤ 765 and tb_y ≥ 0 and tb_y ≤ 1025 then
									set has_photo_above to false
									repeat with img in all_imgs_snap
										set img_pos to position of img
										set img_x to item 1 of img_pos
										set img_y to item 2 of img_pos
										set img_w to width of img
										set img_h to height of img
										if my is_photo_size(img_w, img_h) then
											set img_bottom to img_y + img_h
											set dist to img_bottom - tb_y
											if dist ≥ -15 and dist ≤ 15 then
												set left_dist to img_x - tb_x
												if left_dist ≥ -10 and left_dist ≤ 10 then
													set has_photo_above to true
													exit repeat
												end if
											end if
										end if
									end repeat
									if not has_photo_above then
										set end of labels_to_delete to tb
									end if
								end if
							end if
						end try
					end repeat
					repeat with j from (count of labels_to_delete) to 1 by -1
						delete item j of labels_to_delete
					end repeat
				end tell
			end tell
			
			-- Find highest existing label number
			set highest_existing_label to 0
			tell application "Keynote"
				tell slide slideNumber of theDoc
					set all_tbs to every text item
					repeat with tb in all_tbs
						try
							set tb_text to object text of tb as text
							set tb_pos to position of tb
							set tb_x to item 1 of tb_pos
							set tb_y to item 2 of tb_pos
							if tb_text contains "Item Image" and (count of characters of tb_text) < 50 then
								if tb_x ≥ 0 and tb_x ≤ 765 and tb_y ≥ 0 and tb_y ≤ 1025 then
									set last_space to 0
									set tb_len to count of characters of tb_text
									repeat with c from tb_len to 1 by -1
										if character c of tb_text is " " then
											set last_space to c
											exit repeat
										end if
									end repeat
									if last_space > 0 and last_space < tb_len then
										try
											set label_num to (text (last_space + 1) thru tb_len of tb_text) as integer
											if label_num > highest_existing_label then
												set highest_existing_label to label_num
											end if
										end try
									end if
								end if
							end if
						end try
					end repeat
				end tell
			end tell
			
			-- Add Item Image labels for new photos
			if not is_fresh_slide and (count of new_photo_slots) > 0 then
				set source_idx to 0
				tell application "Keynote"
					tell slide slideNumber of theDoc
						set all_tbs to every text item
						repeat with k from 1 to (count of all_tbs)
							set tb to item k of all_tbs
							try
								set tb_text to object text of tb as text
								if tb_text contains "Item Image" and (count of characters of tb_text) < 50 then
									set tb_pos to position of tb
									set tb_x to item 1 of tb_pos
									set tb_y to item 2 of tb_pos
									if tb_x ≥ 0 and tb_x ≤ 765 and tb_y ≥ 0 and tb_y ≤ 1025 then
										set source_idx to k
										exit repeat
									end if
								end if
							end try
						end repeat
					end tell
				end tell
				if source_idx > 0 then
					set label_counter to 0
					set slot_start to 1
					if is_fresh_template then set slot_start to 2
					repeat with slot_idx from slot_start to (count of new_photo_slots)
						set slot_num to item slot_idx of new_photo_slots
						set label_coord to item slot_idx of new_photo_label_coords
						set label_x to item 1 of label_coord
						set label_y to item 2 of label_coord
						set label_counter to label_counter + 1
						set label_text to "Item Image " & (highest_existing_label + label_counter as integer)
						tell application "Keynote"
							activate
							tell slide slideNumber of theDoc
								set selection of theDoc to {item source_idx of every text item}
							end tell
						end tell
						delay 0.1
						tell application "System Events"
							keystroke "c" using command down
							delay 0.1
							keystroke "v" using command down
							delay 0.1
						end tell
						tell application "Keynote"
							set sel to selection of theDoc
							set new_label to item 1 of sel
							set position of new_label to {label_x, label_y}
							set object text of new_label to label_text
							try
								set color of object text of new_label to {65535, 0, 0}
							end try
						end tell
					end repeat
				end if
			end if
			
			-- Add arrows to new photos on original slide
			tell application "Keynote"
				tell slide slideNumber of theDoc
					set all_imgs to every image
					repeat with img in all_imgs
						set img_pos to position of img
						set img_x to item 1 of img_pos
						set img_y to item 2 of img_pos
						if img_x ≥ 0 and img_x ≤ 765 and img_y ≥ 0 and img_y ≤ 1025 then
							set img_w to width of img
							set img_h to height of img
							if my is_photo_size(img_w, img_h) then
								set is_new_slot to false
								repeat with slot_idx from 1 to (count of new_photo_slots)
									set s to item slot_idx of new_photo_slots
									set sc to item s of coord_list
									set sx to item 1 of sc
									set sy to item 2 of sc
									if (img_x - sx) ≥ -10 and (img_x - sx) ≤ 10 and (img_y - sy) ≥ -10 and (img_y - sy) ≤ 10 then
										set is_new_slot to true
										exit repeat
									end if
								end repeat
								if is_new_slot then
									set img_center_x to img_x + (img_w / 2)
									set img_center_y to img_y + (img_h / 2)
									set new_arrow to make new image with properties {file:arrow_file}
									if arrow_file is red_vert_arrow then
										set arrow_x to img_center_x - ((width of new_arrow) / 2)
										set arrow_y to img_center_y - (height of new_arrow)
									else
										set arrow_x to img_center_x - (width of new_arrow)
										set arrow_y to img_center_y - ((height of new_arrow) / 2)
									end if
									set position of new_arrow to {arrow_x, arrow_y}
								end if
							end if
						end if
					end repeat
				end tell
			end tell
			
			-- Phase 2: Overflow loop
			set all_group_slides to {slideNumber}
			set current_slide to slideNumber
			set contd_suffix to " (cont" & (character id 8217) & "d)"
			set contd_len to length of contd_suffix
			set cont_title_base to slide_title
			repeat
				set base_len to length of cont_title_base
				if base_len > contd_len and text (base_len - contd_len + 1) thru base_len of cont_title_base is contd_suffix then
					set cont_title_base to text 1 thru (base_len - contd_len) of cont_title_base
				else
					exit repeat
				end if
			end repeat
			
			if is_fresh_template then
				-- Labels on this slide run 1..n (slot 1 keeps "Item Image 1",
				-- the rest continue from it), so cont'd labels start at n + 1.
				set photos_placed to (count of new_photo_slots)
			else
				set photos_placed to highest_existing_label + (count of new_photo_slots)
			end if
			
			repeat
				set overflow_count to 0
				tell application "Keynote"
					tell slide current_slide of theDoc
						set all_imgs to every image
						repeat with img in all_imgs
							set img_pos to position of img
							set img_x to item 1 of img_pos
							set img_y to item 2 of img_pos
							if img_y > 1000 and img_x > 750 then
								set img_w to width of img
								set img_h to height of img
								if my is_photo_size(img_w, img_h) then
									set overflow_count to overflow_count + 1
								end if
							end if
						end repeat
					end tell
				end tell
				
				if overflow_count is 0 then exit repeat
				
				-- Insert continuation slide
				tell application "Keynote"
					activate
					set current slide of theDoc to slide current_slide of theDoc
				end tell
				delay 0.2
				tell application "System Events"
					keystroke "a" using command down
					delay 0.1
					keystroke "c" using command down
					delay 0.1
				end tell
				tell application "System Events"
					tell process "Keynote"
						click menu item "New Slide" of menu "Slide" of menu bar 1
					end tell
				end tell
				delay 0.3
				tell application "System Events"
					keystroke "a" using command down
					delay 0.1
					key code 51
					delay 0.1
				end tell
				tell application "System Events"
					keystroke "v" using command down
					delay 0.3
				end tell
				set cont_slide to current_slide + 1
				set end of all_group_slides to cont_slide
				set ri_current_end to ri_current_end + 1
				
				-- De-duplicate page numbers
				tell application "Keynote"
					tell slide cont_slide of theDoc
						set pgnums_to_delete to {}
						set found_first_pgnum to false
						set all_tbs to every text item
						repeat with k from 1 to (count of all_tbs)
							set tb to item k of all_tbs
							try
								set tb_pos to position of tb
								set tb_x to item 1 of tb_pos
								set tb_y to item 2 of tb_pos
								if tb_x > 700 and tb_y > 950 then
									if found_first_pgnum then
										set end of pgnums_to_delete to tb
									else
										set found_first_pgnum to true
									end if
								end if
							end try
						end repeat
						repeat with j from (count of pgnums_to_delete) to 1 by -1
							delete item j of pgnums_to_delete
						end repeat
					end tell
				end tell
				
				-- Write cont'd title
				tell application "Keynote"
					tell slide cont_slide of theDoc
						set all_tbs to every text item
						set best_title_tb to missing value
						set best_title_len to 0
						repeat with tb in all_tbs
							try
								set tb_pos to position of tb
								set tb_x to item 1 of tb_pos
								set tb_y to item 2 of tb_pos
								if tb_y < 50 and tb_x ≥ 0 and tb_x ≤ 765 then
									set tb_len to count of characters of (object text of tb as text)
									if tb_len > best_title_len then
										set best_title_len to tb_len
										set best_title_tb to tb
									end if
								end if
							end try
						end repeat
						if best_title_tb is not missing value then
							set object text of best_title_tb to cont_title_base & contd_suffix
						end if
					end tell
				end tell
				
				-- Clean up continuation slide
				tell application "Keynote"
					tell slide cont_slide of theDoc
						set items_to_delete to {}
						set all_imgs to every image
						repeat with k from 1 to (count of all_imgs)
							set img to item k of all_imgs
							set img_pos to position of img
							set img_x to item 1 of img_pos
							set img_y to item 2 of img_pos
							set img_w to width of img
							set img_h to height of img
							if img_x ≥ 0 and img_x ≤ 765 and img_y ≥ 0 and img_y ≤ 1025 and my is_photo_size(img_w, img_h) then
								set at_grid to false
								repeat with coord in coord_list
									set cx to item 1 of coord
									set cy to item 2 of coord
									if (img_x - cx) ≥ -10 and (img_x - cx) ≤ 10 and (img_y - cy) ≥ -10 and (img_y - cy) ≤ 10 then
										set at_grid to true
										exit repeat
									end if
								end repeat
								if at_grid then set end of items_to_delete to img
							end if
						end repeat
						repeat with j from (count of items_to_delete) to 1 by -1
							delete item j of items_to_delete
						end repeat
						set items_to_delete to {}
						set all_tbs to every text item
						repeat with k from 1 to (count of all_tbs)
							set tb to item k of all_tbs
							try
								set tb_text to object text of tb as text
								set tb_pos to position of tb
								set tb_x to item 1 of tb_pos
								set tb_y to item 2 of tb_pos
								if tb_text contains "Item Image" and (count of characters of tb_text) < 50 then
									if tb_x ≥ 0 and tb_x ≤ 765 and tb_y ≥ 0 and tb_y ≤ 1025 then
										set end of items_to_delete to tb
									end if
								end if
							end try
						end repeat
						repeat with j from (count of items_to_delete) to 1 by -1
							delete item j of items_to_delete
						end repeat
						set items_to_delete to {}
						set all_imgs to every image
						repeat with k from 1 to (count of all_imgs)
							set img to item k of all_imgs
							set img_pos to position of img
							set img_x to item 1 of img_pos
							set img_y to item 2 of img_pos
							set img_w to width of img
							set img_h to height of img
							if img_x ≥ 0 and img_x ≤ 765 and img_y ≥ 0 and img_y ≤ 1025 then
								if img_w ≤ 150 and img_h ≤ 150 then
									set end of items_to_delete to img
								end if
							end if
						end repeat
						repeat with j from (count of items_to_delete) to 1 by -1
							delete item j of items_to_delete
						end repeat
						set items_to_delete to {}
						set all_shps to every shape
						repeat with k from 1 to (count of all_shps)
							set shp to item k of all_shps
							try
								set shp_pos to position of shp
								set shp_x to item 1 of shp_pos
								set shp_y to item 2 of shp_pos
								if shp_x ≥ 0 and shp_x ≤ 765 and shp_y ≥ 0 and shp_y ≤ 1025 then
									if not (shp_x > 700 and shp_y > 950) then
										set end of items_to_delete to shp
									end if
								end if
							end try
						end repeat
						repeat with j from (count of items_to_delete) to 1 by -1
							delete item j of items_to_delete
						end repeat
					end tell
				end tell
				
				-- Place overflow photos on continuation slide
				set cont_new_photo_slots to {}
				set cont_new_photo_label_coords to {}
				tell application "Keynote"
					tell slide cont_slide of theDoc
						set overflow_imgs to {}
						set all_imgs to every image
						repeat with img in all_imgs
							set img_pos to position of img
							set img_x to item 1 of img_pos
							set img_y to item 2 of img_pos
							if img_y > 1000 and img_x > 750 then
								set img_w to width of img
								set img_h to height of img
								if my is_photo_size(img_w, img_h) then
									set end of overflow_imgs to img
								end if
							end if
						end repeat
						set normal_overflow to {}
						set wide_overflow to {}
						set map_overflow to {}
						repeat with img in overflow_imgs
							set img_w to width of img
							set img_h to height of img
							if my is_map_size(img_w, img_h) then
								set end of map_overflow to img
							else if my is_wide_size(img_w, img_h) then
								set end of wide_overflow to img
							else
								set end of normal_overflow to img
							end if
						end repeat
						set ordered_overflow to normal_overflow & wide_overflow & map_overflow
						set free_slots to {}
						repeat with slot_num from 1 to max_slots
							set end of free_slots to slot_num
						end repeat
						set free_slot_index to 1
						repeat with img in ordered_overflow
							if free_slot_index > (count of free_slots) then
								set position of img to {800, 1050}
							else
								set img_w to width of img
								set img_h to height of img
								set is_wide to my is_wide_size(img_w, img_h)
								if my is_map_size(img_w, img_h) then
									-- Floor elevation map: needs a row-start slot with its whole span free
									set found_map_slot to false
									repeat while free_slot_index ≤ (count of free_slots) and not found_map_slot
										set candidate to (item free_slot_index of free_slots) as integer
										set span_free to (map_valid_slots contains candidate)
										if span_free then
											repeat with extra from 1 to (map_span - 1)
												if not (free_slots contains (candidate + extra)) then
													set span_free to false
													exit repeat
												end if
											end repeat
										end if
										if span_free then
											set found_map_slot to true
										else
											set free_slot_index to free_slot_index + 1
										end if
									end repeat
									if found_map_slot then
										set target_slot to item free_slot_index of free_slots
										set position of img to item target_slot of coord_list
										set end of cont_new_photo_slots to (target_slot as integer)
										set end of cont_new_photo_label_coords to {50, (item 2 of (item target_slot of coord_list)) + img_h + 6}
										set free_slot_index to free_slot_index + map_span
									else
										set position of img to {800, 1050}
									end if
								else if is_wide and not has_landscape then
									set valid_wide_slots to {1, 2, 4, 5, 7, 8}
									set found_wide_slot to false
									repeat while free_slot_index ≤ (count of free_slots) and not found_wide_slot
										set candidate to item free_slot_index of free_slots
										set is_valid to false
										repeat with vs in valid_wide_slots
											if (vs as integer) is equal to (candidate as integer) then
												set is_valid to true
												exit repeat
											end if
										end repeat
										if is_valid then
											set found_wide_slot to true
										else
											set free_slot_index to free_slot_index + 1
										end if
									end repeat
									if found_wide_slot then
										set target_slot to item free_slot_index of free_slots
										set position of img to item target_slot of coord_list
										set end of cont_new_photo_slots to (target_slot as integer)
										set end of cont_new_photo_label_coords to item target_slot of label_coord_list
										set free_slot_index to free_slot_index + 2
									else
										set position of img to {800, 1050}
									end if
								else
									set target_slot to item free_slot_index of free_slots
									set position of img to item target_slot of coord_list
									set end of cont_new_photo_slots to (target_slot as integer)
									set end of cont_new_photo_label_coords to item target_slot of label_coord_list
									set free_slot_index to free_slot_index + 1
								end if
							end if
						end repeat
					end tell
				end tell
				
				if (count of cont_new_photo_slots) is 0 then
					display dialog "Safety exit: nothing placed on cont slide " & cont_slide & ". Stopping." buttons {"OK"} default button "OK"
					exit repeat
				end if
				
				-- Labels for continuation slide
				set cont_source_idx to 0
				tell application "Keynote"
					tell slide slideNumber of theDoc
						set all_tbs to every text item
						repeat with k from 1 to (count of all_tbs)
							set tb to item k of all_tbs
							try
								set tb_text to object text of tb as text
								if tb_text contains "Item Image" and (count of characters of tb_text) < 50 then
									set tb_pos to position of tb
									set tb_x to item 1 of tb_pos
									set tb_y to item 2 of tb_pos
									if tb_x ≥ 0 and tb_x ≤ 765 and tb_y ≥ 0 and tb_y ≤ 1025 then
										set cont_source_idx to k
										exit repeat
									end if
								end if
							end try
						end repeat
					end tell
				end tell
				if cont_source_idx > 0 and (count of cont_new_photo_slots) > 0 then
					repeat with slot_idx from 1 to (count of cont_new_photo_slots)
						set slot_num to item slot_idx of cont_new_photo_slots
						set label_coord to item slot_idx of cont_new_photo_label_coords
						set label_x to item 1 of label_coord
						set label_y to item 2 of label_coord
						set label_text to "Item Image " & (photos_placed + slot_idx as integer)
						tell application "Keynote"
							activate
							set current slide of theDoc to slide slideNumber of theDoc
							tell slide slideNumber of theDoc
								set selection of theDoc to {item cont_source_idx of every text item}
							end tell
						end tell
						delay 0.1
						tell application "System Events"
							keystroke "c" using command down
							delay 0.1
						end tell
						tell application "Keynote"
							activate
							set current slide of theDoc to slide cont_slide of theDoc
						end tell
						delay 0.1
						tell application "System Events"
							keystroke "v" using command down
							delay 0.1
						end tell
						tell application "Keynote"
							set sel to selection of theDoc
							set new_label to item 1 of sel
							set position of new_label to {label_x, label_y}
							set object text of new_label to label_text
							try
								set color of object text of new_label to {65535, 0, 0}
							end try
						end tell
					end repeat
				end if
				
				-- Arrows for continuation slide
				tell application "Keynote"
					tell slide cont_slide of theDoc
						set all_imgs to every image
						repeat with img in all_imgs
							set img_pos to position of img
							set img_x to item 1 of img_pos
							set img_y to item 2 of img_pos
							if img_x ≥ 0 and img_x ≤ 765 and img_y ≥ 0 and img_y ≤ 1025 then
								set img_w to width of img
								set img_h to height of img
								if my is_photo_size(img_w, img_h) then
									set is_new_slot to false
									repeat with slot_idx from 1 to (count of cont_new_photo_slots)
										set s to item slot_idx of cont_new_photo_slots
										set sc to item s of coord_list
										set sx to item 1 of sc
										set sy to item 2 of sc
										if (img_x - sx) ≥ -10 and (img_x - sx) ≤ 10 and (img_y - sy) ≥ -10 and (img_y - sy) ≤ 10 then
											set is_new_slot to true
											exit repeat
										end if
									end repeat
									if is_new_slot then
										set img_center_x to img_x + (img_w / 2)
										set img_center_y to img_y + (img_h / 2)
										set new_arrow to make new image with properties {file:arrow_file}
										if arrow_file is red_vert_arrow then
											set arrow_x to img_center_x - ((width of new_arrow) / 2)
											set arrow_y to img_center_y - (height of new_arrow)
										else
											set arrow_x to img_center_x - (width of new_arrow)
											set arrow_y to img_center_y - ((height of new_arrow) / 2)
										end if
										set position of new_arrow to {arrow_x, arrow_y}
									end if
								end if
							end if
						end repeat
					end tell
				end tell
				
				set photos_placed to photos_placed + (count of cont_new_photo_slots)
				set current_slide to cont_slide
			end repeat
			
			-- Phase 3: Body text handling
			set last_slide to item (count of all_group_slides) of all_group_slides
			
			set last_effective_slots to 0
			tell application "Keynote"
				tell slide last_slide of theDoc
					repeat with img in (every image)
						set img_pos to position of img
						set img_x to item 1 of img_pos
						set img_y to item 2 of img_pos
						set img_w to width of img
						set img_h to height of img
						if img_x ≥ 0 and img_x ≤ 765 and img_y ≥ 0 and img_y ≤ 1025 and my is_photo_size(img_w, img_h) then
							if my is_wide_size(img_w, img_h) then
								set last_effective_slots to last_effective_slots + 2
							else
								set last_effective_slots to last_effective_slots + 1
							end if
						end if
					end repeat
				end tell
			end tell
			
			set needs_text_slide to false
			tell application "Keynote"
				tell slide last_slide of theDoc
					set check_wide_row to 0
					set check_map_y to 0
					set check_eff_slots to last_effective_slots
					repeat with img in (every image)
						set img_pos to position of img
						set img_x to item 1 of img_pos
						set img_y to item 2 of img_pos
						set img_w to width of img
						set img_h to height of img
						if img_x ≥ 0 and img_x ≤ 765 and img_y ≥ 0 and img_y ≤ 1025 and my is_photo_size(img_w, img_h) then
							if my is_map_size(img_w, img_h) then
								set check_map_y to img_y + img_h + 53
							else if my is_wide_size(img_w, img_h) then
								if img_y < 300 then
									set check_wide_row to 1
								else if img_y < 600 then
									set check_wide_row to 2
								else
									set check_wide_row to 3
								end if
							end if
						end if
					end repeat
					set check_next_row_y to 57
					set check_bottom_row_y to 0
					if check_wide_row > 0 then
						if check_wide_row is 1 then
							set check_next_row_y to 377
						else if check_wide_row is 2 then
							set check_next_row_y to 677
						else
							set check_next_row_y to 957
						end if
					else
						if check_eff_slots ≥ 7 then
							set check_bottom_row_y to 657
							set check_next_row_y to 957
						else if check_eff_slots ≥ 4 then
							set check_bottom_row_y to 357
							set check_next_row_y to 657
						else if check_eff_slots ≥ 1 then
							set check_bottom_row_y to 57
							set check_next_row_y to 357
						end if
					end if
					set all_tbs to every text item
					repeat with tb in all_tbs
						try
							set tb_pos to position of tb
							set tb_x to item 1 of tb_pos
							set tb_y to item 2 of tb_pos
							set tb_text to object text of tb as text
							set char_count to count of characters of tb_text
							if char_count > 100 and tb_x ≥ -10 and tb_x ≤ 775 and tb_y ≥ -10 and tb_y ≤ 1035 then
								set target_w to body_width
								set actual_y to check_next_row_y
								if check_map_y > 0 then
									set actual_y to check_map_y
								else if check_wide_row is 0 then
									if check_eff_slots mod 3 is 1 then
										if char_count ≤ 2000 then
											set target_w to 465
											set actual_y to check_bottom_row_y
										end if
									else if check_eff_slots mod 3 is 2 then
										if char_count ≤ 650 then
											set target_w to 232
											set actual_y to check_bottom_row_y
										end if
									end if
								end if
								set orig_w to width of tb
								set width of tb to target_w
								set tb_h to height of tb
								set width of tb to orig_w
								if actual_y + tb_h > 1020 then
									set needs_text_slide to true
								end if
								exit repeat
							end if
						end try
					end repeat
				end tell
			end tell
			
			if needs_text_slide then
				tell application "Keynote"
					activate
					set current slide of theDoc to slide last_slide of theDoc
				end tell
				delay 0.2
				tell application "System Events"
					keystroke "a" using command down
					delay 0.1
					keystroke "c" using command down
					delay 0.1
				end tell
				tell application "System Events"
					tell process "Keynote"
						click menu item "New Slide" of menu "Slide" of menu bar 1
					end tell
				end tell
				delay 0.3
				tell application "System Events"
					keystroke "a" using command down
					delay 0.1
					key code 51
					delay 0.1
				end tell
				tell application "System Events"
					keystroke "v" using command down
					delay 0.3
				end tell
				set text_slide to last_slide + 1
				set end of all_group_slides to text_slide
				set ri_current_end to ri_current_end + 1
				
				-- De-dup page numbers
				tell application "Keynote"
					tell slide text_slide of theDoc
						set pgnums_to_delete to {}
						set found_first_pgnum to false
						set all_tbs to every text item
						repeat with k from 1 to (count of all_tbs)
							set tb to item k of all_tbs
							try
								set tb_pos to position of tb
								set tb_x to item 1 of tb_pos
								set tb_y to item 2 of tb_pos
								if tb_x > 700 and tb_y > 950 then
									if found_first_pgnum then
										set end of pgnums_to_delete to tb
									else
										set found_first_pgnum to true
									end if
								end if
							end try
						end repeat
						repeat with j from (count of pgnums_to_delete) to 1 by -1
							delete item j of pgnums_to_delete
						end repeat
					end tell
				end tell
				
				-- Write title
				tell application "Keynote"
					tell slide text_slide of theDoc
						set all_tbs to every text item
						set best_title_tb to missing value
						set best_title_len to 0
						repeat with tb in all_tbs
							try
								set tb_pos to position of tb
								set tb_x to item 1 of tb_pos
								set tb_y to item 2 of tb_pos
								if tb_y < 50 and tb_x ≥ 0 and tb_x ≤ 765 then
									set tb_len to count of characters of (object text of tb as text)
									if tb_len > best_title_len then
										set best_title_len to tb_len
										set best_title_tb to tb
									end if
								end if
							end try
						end repeat
						if best_title_tb is not missing value then
							set object text of best_title_tb to cont_title_base & contd_suffix
						end if
					end tell
				end tell
				
				-- Delete photos, arrows, labels from text slide
				tell application "Keynote"
					tell slide text_slide of theDoc
						set items_to_delete to {}
						set all_imgs to every image
						repeat with k from 1 to (count of all_imgs)
							set img to item k of all_imgs
							set img_pos to position of img
							set img_x to item 1 of img_pos
							set img_y to item 2 of img_pos
							set img_w to width of img
							set img_h to height of img
							if img_x ≥ 0 and img_x ≤ 765 and img_y ≥ 0 and img_y ≤ 1025 and my is_photo_size(img_w, img_h) then
								set end of items_to_delete to img
							end if
						end repeat
						repeat with j from (count of items_to_delete) to 1 by -1
							delete item j of items_to_delete
						end repeat
						set items_to_delete to {}
						set all_imgs to every image
						repeat with k from 1 to (count of all_imgs)
							set img to item k of all_imgs
							set img_pos to position of img
							set img_x to item 1 of img_pos
							set img_y to item 2 of img_pos
							set img_w to width of img
							set img_h to height of img
							if img_x ≥ 0 and img_x ≤ 765 and img_y ≥ 0 and img_y ≤ 1025 then
								if img_w ≤ 150 and img_h ≤ 150 then set end of items_to_delete to img
							end if
						end repeat
						repeat with j from (count of items_to_delete) to 1 by -1
							delete item j of items_to_delete
						end repeat
						set items_to_delete to {}
						set all_shps to every shape
						repeat with k from 1 to (count of all_shps)
							set shp to item k of all_shps
							try
								set shp_pos to position of shp
								set shp_x to item 1 of shp_pos
								set shp_y to item 2 of shp_pos
								if shp_x ≥ 0 and shp_x ≤ 765 and shp_y ≥ 0 and shp_y ≤ 1025 then
									if not (shp_x > 700 and shp_y > 950) then set end of items_to_delete to shp
								end if
							end try
						end repeat
						repeat with j from (count of items_to_delete) to 1 by -1
							delete item j of items_to_delete
						end repeat
						set items_to_delete to {}
						set all_tbs to every text item
						repeat with k from 1 to (count of all_tbs)
							set tb to item k of all_tbs
							try
								set tb_text to object text of tb as text
								set tb_pos to position of tb
								set tb_x to item 1 of tb_pos
								set tb_y to item 2 of tb_pos
								if tb_text contains "Item Image" and (count of characters of tb_text) < 50 then
									if tb_x ≥ 0 and tb_x ≤ 765 and tb_y ≥ 0 and tb_y ≤ 1025 then
										set end of items_to_delete to tb
									end if
								end if
							end try
						end repeat
						repeat with j from (count of items_to_delete) to 1 by -1
							delete item j of items_to_delete
						end repeat
					end tell
				end tell
				
				-- Place body text at top of text slide
				tell application "Keynote"
					tell slide text_slide of theDoc
						set all_tbs to every text item
						repeat with tb in all_tbs
							try
								set tb_pos to position of tb
								set tb_x to item 1 of tb_pos
								set tb_y to item 2 of tb_pos
								set tb_text to object text of tb as text
								set char_count to count of characters of tb_text
								if char_count > 100 and tb_x ≥ -10 and tb_x ≤ 775 and tb_y ≥ -10 and tb_y ≤ 1035 then
									set width of tb to body_width
									set position of tb to {34, 57}
								end if
							end try
						end repeat
					end tell
				end tell
				set last_slide to text_slide
			end if
			
			-- Move body text off-canvas on non-last slides
			if (count of all_group_slides) > 1 then
				repeat with g from 1 to ((count of all_group_slides) - 1)
					set this_slide to item g of all_group_slides
					tell application "Keynote"
						tell slide this_slide of theDoc
							set all_tbs to every text item
							repeat with tb in all_tbs
								try
									set tb_pos to position of tb
									set tb_x to item 1 of tb_pos
									set tb_y to item 2 of tb_pos
									set char_count to count of characters of (object text of tb as text)
									if char_count > 100 and tb_x ≥ -10 and tb_x ≤ 775 and tb_y ≥ -10 and tb_y ≤ 1035 then
										set position of tb to {-2000, -2000}
									end if
								end try
							end repeat
						end tell
					end tell
				end repeat
			end if
			
			-- Reposition body text on last slide
			tell application "Keynote"
				tell slide last_slide of theDoc
					set wide_photo_row to 0
					set map_text_y to 0
					repeat with img in (every image)
						set img_pos to position of img
						set img_x to item 1 of img_pos
						set img_y to item 2 of img_pos
						set img_w to width of img
						set img_h to height of img
						if img_x ≥ 0 and img_x ≤ 765 and img_y ≥ 0 and img_y ≤ 1025 and my is_photo_size(img_w, img_h) then
							if my is_map_size(img_w, img_h) then
								set map_text_y to img_y + img_h + 53
							else if my is_wide_size(img_w, img_h) then
								if img_y < 300 then
									set wide_photo_row to 1
								else if img_y < 600 then
									set wide_photo_row to 2
								else
									set wide_photo_row to 3
								end if
							end if
						end if
					end repeat
					set effective_slots to 0
					repeat with img in (every image)
						set img_pos to position of img
						set img_x to item 1 of img_pos
						set img_y to item 2 of img_pos
						set img_w to width of img
						set img_h to height of img
						if img_x ≥ 0 and img_x ≤ 765 and img_y ≥ 0 and img_y ≤ 1025 and my is_photo_size(img_w, img_h) then
							if my is_wide_size(img_w, img_h) then
								set effective_slots to effective_slots + 2
							else
								set effective_slots to effective_slots + 1
							end if
						end if
					end repeat
					set all_tbs to every text item
					repeat with tb in all_tbs
						try
							set tb_pos to position of tb
							set tb_x to item 1 of tb_pos
							set tb_y to item 2 of tb_pos
							set tb_text to object text of tb as text
							set char_count to count of characters of tb_text
							if char_count > 100 and tb_x ≥ -10 and tb_x ≤ 775 and tb_y ≥ -10 and tb_y ≤ 1035 then
								if map_text_y > 0 then
									-- Floor elevation map: full-width text below the map label
									set width of tb to body_width
									set position of tb to {34, map_text_y}
								else if wide_photo_row > 0 then
									if wide_photo_row is 1 then
										set text_y to 377
									else if wide_photo_row is 2 then
										set text_y to 677
									else
										set text_y to 957
									end if
									set width of tb to body_width
									set position of tb to {34, text_y}
								else
									set bottom_row_y to 0
									set next_row_y to 57
									if effective_slots ≥ 7 then
										set bottom_row_y to 657
										set next_row_y to 957
									else if effective_slots ≥ 4 then
										set bottom_row_y to 357
										set next_row_y to 657
									else if effective_slots ≥ 1 then
										set bottom_row_y to 57
										set next_row_y to 357
									end if
									if effective_slots mod 3 is 0 then
										set width of tb to body_width
										set position of tb to {34, next_row_y}
									else if effective_slots mod 3 is 1 then
										if char_count > 2000 then
											set width of tb to body_width
											set position of tb to {34, next_row_y}
										else
											set width of tb to 465
											set position of tb to {269, bottom_row_y}
										end if
									else if effective_slots mod 3 is 2 then
										if char_count > 650 then
											set width of tb to body_width
											set position of tb to {34, next_row_y}
										else
											set width of tb to 232
											set position of tb to {502, bottom_row_y}
										end if
									end if
								end if
							end if
						end try
					end repeat
				end tell
			end tell
			
			-- Advance past all slides in this group
			set ri_i to ri_i + (count of all_group_slides)
			
		end if -- end Foundation plan skip
	end repeat
	
	-- =====================================================
	-- PROGRAM 4: SNAP PHOTOS TO GRID
	-- =====================================================
else if program_choice is "4 - Snap Photos to Grid" then
	
	set theFile to ""
	tell application "Keynote"
		if (count of documents) > 0 then
			set frontName to name of front document
			set useOpen to button returned of (display dialog "Detected open file: " & frontName & return & "Use this file?" buttons {"Choose Different File", "Use This File"} default button "Use This File")
			if useOpen is "Use This File" then
				set theFile to POSIX path of (file of front document as alias)
			end if
		end if
	end tell
	if theFile is "" then
		set theFile to POSIX path of (choose file with prompt "Select the Keynote file:" of type {"key"})
	end if
	tell application "Keynote"
		activate
		if not (exists document theFile) then
			set theDoc to open theFile
		else
			set theDoc to document theFile
		end if
	end tell
	
	set detected_slide to 10
	tell application "Keynote"
		try
			set skip_states to skipped of every slide of theDoc
			set visible_num to slide number of current slide of theDoc
			set visible_count to 0
			repeat with s from 1 to (count of skip_states)
				if item s of skip_states is false then
					set visible_count to visible_count + 1
					if visible_count is equal to visible_num then
						set detected_slide to s
						exit repeat
					end if
				end if
			end repeat
		end try
	end tell
	set slideNumber to detected_slide
	
	tell application "Keynote"
		activate
		tell slide slideNumber of theDoc
			set on_page_images to {}
			set has_landscape to false
			repeat with img in (every image)
				set img_pos to position of img
				set img_x to item 1 of img_pos
				set img_y to item 2 of img_pos
				set img_w to width of img
				set img_h to height of img
				if img_x ≥ -5 and img_x ≤ 775 and img_y ≥ -5 and img_y ≤ 1030 and my is_photo_size(img_w, img_h) then
					set end of on_page_images to {img, img_x, img_y, img_w, img_h}
					if my is_land_size(img_w, img_h) then
						set has_landscape to true
					end if
				end if
			end repeat
			if has_landscape then
				set coord_list to {{41, 73}, {394, 73}, {41, 373}, {394, 373}, {41, 673}, {394, 673}}
				set label_coord_list to {{50, 330}, {400, 330}, {50, 630}, {400, 630}, {50, 930}, {400, 930}}
				set map_valid_slots to {1, 3}
				set map_span to 4
			else
				set coord_list to {{50, 57}, {284, 57}, {518, 57}, {50, 357}, {284, 357}, {518, 357}, {50, 657}, {284, 657}, {518, 657}}
				set label_coord_list to {{50, 330}, {284, 330}, {518, 330}, {50, 630}, {284, 630}, {518, 630}, {50, 930}, {284, 930}, {518, 930}}
				set map_valid_slots to {1, 4}
				set map_span to 6
			end if
			
			-- Snap each photo to its nearest grid position
			-- Floor elevation map is always numbered last
			set non_map_entries to {}
			set map_entries to {}
			repeat with k from 1 to (count of on_page_images)
				set this_entry to item k of on_page_images
				if my is_map_size(item 4 of this_entry, item 5 of this_entry) then
					set end of map_entries to this_entry
				else
					set end of non_map_entries to this_entry
				end if
			end repeat
			set on_page_images to non_map_entries & map_entries
			repeat with entry in on_page_images
				set img to item 1 of entry
				set img_x to item 2 of entry
				set img_y to item 3 of entry
				set best_dist to 999999
				set best_coord to item 1 of coord_list
				set snap_candidates to coord_list
				if my is_map_size(item 4 of entry, item 5 of entry) then
					set snap_candidates to {}
					repeat with ms in map_valid_slots
						set end of snap_candidates to item (ms as integer) of coord_list
					end repeat
				end if
				repeat with coord in snap_candidates
					set dx to img_x - (item 1 of coord)
					set dy to img_y - (item 2 of coord)
					set dist to (dx * dx) + (dy * dy)
					if dist < best_dist then
						set best_dist to dist
						set best_coord to coord
					end if
				end repeat
				set position of img to best_coord
			end repeat
			
			-- Clean up textboxes
			set all_textboxes to every text item
			set all_images to every image
			set textboxes_to_delete to {}
			repeat with tb in all_textboxes
				try
					set tb_pos to position of tb
					set tb_x to item 1 of tb_pos
					set tb_y to item 2 of tb_pos
					set tb_text to object text of tb as text
					set char_count to count of characters of tb_text
					set font_size to 0
					try
						if char_count > 0 then set font_size to size of character 1 of tb
					end try
					if tb_x ≥ 0 and tb_x ≤ 765 and tb_y ≥ 0 and tb_y < 1025 then
						if tb_y > 880 and not (tb_x > 700 and tb_y > 950) and font_size is not equal to 12 and tb_y is not equal to 930 then
							set end of textboxes_to_delete to tb
						else if char_count < 50 and tb_text contains "Item Image" then
							set has_image_above to false
							repeat with img in all_images
								set img_pos to position of img
								set img_w to width of img
								set img_h to height of img
								set img_bottom to (item 2 of img_pos) + img_h
								set distance to img_bottom - tb_y
								if distance ≥ -30 and distance ≤ 30 then
									if ((item 1 of img_pos) - tb_x) ≥ -20 and ((item 1 of img_pos) - tb_x) ≤ 20 then
										set has_image_above to true
										exit repeat
									end if
								end if
							end repeat
							if not has_image_above then set end of textboxes_to_delete to tb
						end if
					end if
				end try
			end repeat
			repeat with j from (count of textboxes_to_delete) to 1 by -1
				delete item j of textboxes_to_delete
			end repeat
			
			-- Add missing Item Image labels
			set all_images to every image
			set all_textboxes to every text item
			set slot_counter to 0
			repeat with entry in on_page_images
				set img to item 1 of entry
				set img_pos to position of img
				set img_x to item 1 of img_pos
				set img_y to item 2 of img_pos
				set slot_counter to slot_counter + 1
				set img_slot to slot_counter
				repeat with s from 1 to (count of coord_list)
					set cx to item 1 of (item s of coord_list)
					set cy to item 2 of (item s of coord_list)
					if (img_x - cx) ≥ -10 and (img_x - cx) ≤ 10 and (img_y - cy) ≥ -10 and (img_y - cy) ≤ 10 then
						set img_slot to s
						exit repeat
					end if
				end repeat
				set label_coord to item img_slot of label_coord_list
				if my is_map_size(item 4 of entry, item 5 of entry) then set label_coord to {50, img_y + (item 5 of entry) + 6}
				set label_x to item 1 of label_coord
				set label_y to item 2 of label_coord
				set label_exists to false
				repeat with tb in all_textboxes
					try
						set tb_text to object text of tb as text
						set tb_pos to position of tb
						set tb_x to item 1 of tb_pos
						set tb_y to item 2 of tb_pos
						if tb_text contains "Item Image" and (count of characters of tb_text) < 50 then
							if (tb_x - label_x) ≥ -15 and (tb_x - label_x) ≤ 15 and (tb_y - label_y) ≥ -15 and (tb_y - label_y) ≤ 15 then
								set label_exists to true
								exit repeat
							end if
						end if
					end try
				end repeat
				if not label_exists then
					set source_idx to 0
					repeat with k from 1 to (count of all_textboxes)
						set tb to item k of all_textboxes
						try
							set tb_text to object text of tb as text
							if tb_text contains "Item Image" and (count of characters of tb_text) < 50 then
								set tb_pos to position of tb
								set tb_x to item 1 of tb_pos
								set tb_y to item 2 of tb_pos
								if tb_x ≥ 0 and tb_x ≤ 765 and tb_y ≥ 0 and tb_y ≤ 1025 then
									set source_idx to k
									exit repeat
								end if
							end if
						end try
					end repeat
					if source_idx > 0 then
						set label_text to "Item Image " & (slot_counter as integer)
						set selection of theDoc to {item source_idx of every text item}
						tell application "System Events"
							keystroke "c" using command down
							delay 0.1
							keystroke "v" using command down
							delay 0.1
						end tell
						tell application "Keynote"
							set sel to selection of theDoc
							set new_label to item 1 of sel
							set position of new_label to {label_x, label_y}
							set object text of new_label to label_text
						end tell
					end if
				end if
			end repeat
			
			-- Position body text box
			set slide_title to ""
			set all_textboxes to every text item
			repeat with tb in all_textboxes
				try
					set tb_pos to position of tb
					if (item 2 of tb_pos) < 50 then
						set slide_title to object text of tb as text
						exit repeat
					end if
				end try
			end repeat
			set body_width to 700
			if slide_title contains "Observed Condition - Concrete cracking/spalling from steel rebar rusting" then set body_width to 535
			set wide_photo_row to 0
			set map_text_y to 0
			repeat with img in (every image)
				set img_pos to position of img
				set img_x to item 1 of img_pos
				set img_y to item 2 of img_pos
				set img_w to width of img
				set img_h to height of img
				if img_x ≥ 0 and img_x ≤ 765 and img_y ≥ 0 and img_y ≤ 1025 and my is_photo_size(img_w, img_h) then
					if my is_map_size(img_w, img_h) then
						set map_text_y to img_y + img_h + 53
					else if my is_wide_size(img_w, img_h) then
						if img_y < 300 then
							set wide_photo_row to 1
						else if img_y < 600 then
							set wide_photo_row to 2
						else
							set wide_photo_row to 3
						end if
					end if
				end if
			end repeat
			set effective_slots to 0
			repeat with img in (every image)
				set img_pos to position of img
				set img_x to item 1 of img_pos
				set img_y to item 2 of img_pos
				set img_w to width of img
				set img_h to height of img
				if img_x ≥ 0 and img_x ≤ 765 and img_y ≥ 0 and img_y ≤ 1025 and my is_photo_size(img_w, img_h) then
					if my is_wide_size(img_w, img_h) then
						set effective_slots to effective_slots + 2
					else
						set effective_slots to effective_slots + 1
					end if
				end if
			end repeat
			repeat with tb in all_textboxes
				try
					set tb_pos to position of tb
					set tb_x to item 1 of tb_pos
					set tb_y to item 2 of tb_pos
					set tb_text to object text of tb as text
					set char_count to count of characters of tb_text
					if char_count > 100 and tb_x ≥ -10 and tb_x ≤ 775 and tb_y ≥ -10 and tb_y ≤ 1035 then
						if map_text_y > 0 then
							-- Floor elevation map: full-width text below the map label
							set width of tb to body_width
							set position of tb to {34, map_text_y}
						else if wide_photo_row > 0 then
							if wide_photo_row is 1 then
								set text_y to 377
							else if wide_photo_row is 2 then
								set text_y to 677
							else
								set text_y to 957
							end if
							set width of tb to body_width
							set position of tb to {34, text_y}
						else
							set bottom_row_y to 0
							set next_row_y to 57
							if effective_slots ≥ 7 then
								set bottom_row_y to 657
								set next_row_y to 957
							else if effective_slots ≥ 4 then
								set bottom_row_y to 357
								set next_row_y to 657
							else if effective_slots ≥ 1 then
								set bottom_row_y to 57
								set next_row_y to 357
							end if
							if effective_slots mod 3 is 0 then
								set width of tb to body_width
								set position of tb to {34, next_row_y}
							else if effective_slots mod 3 is 1 then
								if char_count > 2000 then
									set width of tb to body_width
									set position of tb to {34, next_row_y}
								else
									set width of tb to 465
									set position of tb to {269, bottom_row_y}
								end if
							else if effective_slots mod 3 is 2 then
								if char_count > 650 then
									set width of tb to body_width
									set position of tb to {34, next_row_y}
								else
									set width of tb to 232
									set position of tb to {502, bottom_row_y}
								end if
							end if
						end if
					end if
				end try
			end repeat
		end tell
	end tell
	
	-- =====================================================
	-- PROGRAM 5: CONDENSE SLIDES
	-- =====================================================
else if program_choice is "5 - Condense Slides" then
	
	set theFile to ""
	tell application "Keynote"
		if (count of documents) > 0 then
			set frontName to name of front document
			set useOpen to button returned of (display dialog "Detected open file: " & frontName & return & "Use this file?" buttons {"Choose Different File", "Use This File"} default button "Use This File")
			if useOpen is "Use This File" then
				set theFile to POSIX path of (file of front document as alias)
			end if
		end if
	end tell
	if theFile is "" then
		set theFile to POSIX path of (choose file with prompt "Select the Keynote file:" of type {"key"})
	end if
	set folderPath to do shell script "dirname " & quoted form of theFile
	tell application "Keynote"
		activate
		if not (exists document theFile) then
			set theDoc to open theFile
		else
			set theDoc to document theFile
		end if
	end tell
	set detected_start to 6
	set detected_end to 20
	tell application "Keynote"
		set skip_states to skipped of every slide of theDoc
		set found_start to false
		repeat with s from 1 to (count of skip_states)
			if item s of skip_states is false then
				tell slide s of theDoc
					repeat with img in (every image)
						set img_w to width of img
						set img_h to height of img
						if my near_size(img_w, img_h, 200, 267) then
							if not found_start then
								set detected_start to s
								set found_start to true
							else
								set detected_end to s
							end if
							exit repeat
						end if
					end repeat
				end tell
			end if
		end repeat
	end tell
	set startPage to detected_start
	set endPage to detected_end
	set i to startPage + 1
	set current_end to endPage
	repeat while i ≤ current_end
		set current_top to 9999
		set current_bottom to 0
		set has_content to false
		tell application "Keynote"
			tell slide i of theDoc
				repeat with tb in (every text item)
					try
						set tb_pos to position of tb
						set tb_x to item 1 of tb_pos
						set tb_y to item 2 of tb_pos
						set tb_h to height of tb
						if tb_x ≥ 0 and tb_x ≤ 765 and tb_y ≥ 0 and tb_y ≤ 1000 and not (tb_x > 700 and tb_y > 950) then
							if tb_y < current_top then set current_top to tb_y
							if (tb_y + tb_h) > current_bottom then set current_bottom to (tb_y + tb_h)
							set has_content to true
						end if
					end try
				end repeat
				repeat with img in (every image)
					try
						set img_pos to position of img
						set img_x to item 1 of img_pos
						set img_y to item 2 of img_pos
						set img_h to height of img
						if img_x ≥ 0 and img_x ≤ 765 and img_y ≥ 0 and img_y ≤ 1000 then
							if img_y < current_top then set current_top to img_y
							if (img_y + img_h) > current_bottom then set current_bottom to (img_y + img_h)
							set has_content to true
						end if
					end try
				end repeat
				repeat with shp in (every shape)
					try
						set shp_pos to position of shp
						set shp_x to item 1 of shp_pos
						set shp_y to item 2 of shp_pos
						set shp_h to height of shp
						if shp_x ≥ 0 and shp_x ≤ 765 and shp_y ≥ 0 and shp_y ≤ 1000 then
							if shp_y < current_top then set current_top to shp_y
							if (shp_y + shp_h) > current_bottom then set current_bottom to (shp_y + shp_h)
							set has_content to true
						end if
					end try
				end repeat
			end tell
		end tell
		if has_content then
			set content_height to current_bottom - current_top
			set prev_bottom to 0
			tell application "Keynote"
				tell slide (i - 1) of theDoc
					repeat with tb in (every text item)
						try
							set tb_pos to position of tb
							set tb_x to item 1 of tb_pos
							set tb_y to item 2 of tb_pos
							set tb_h to height of tb
							if tb_x ≥ 0 and tb_x ≤ 765 and tb_y ≥ 0 and tb_y ≤ 1000 and not (tb_x > 700 and tb_y > 950) then
								if (tb_y + tb_h) > prev_bottom then set prev_bottom to (tb_y + tb_h)
							end if
						end try
					end repeat
					repeat with img in (every image)
						try
							set img_pos to position of img
							set img_x to item 1 of img_pos
							set img_y to item 2 of img_pos
							set img_h to height of img
							if img_x ≥ 0 and img_x ≤ 765 and img_y ≥ 0 and img_y ≤ 1000 then
								if (img_y + img_h) > prev_bottom then set prev_bottom to (img_y + img_h)
							end if
						end try
					end repeat
					repeat with shp in (every shape)
						try
							set shp_pos to position of shp
							set shp_x to item 1 of shp_pos
							set shp_y to item 2 of shp_pos
							set shp_h to height of shp
							if shp_x ≥ 0 and shp_x ≤ 765 and shp_y ≥ 0 and shp_y ≤ 1000 then
								if (shp_y + shp_h) > prev_bottom then set prev_bottom to (shp_y + shp_h)
							end if
						end try
					end repeat
				end tell
			end tell
			-- Section spacing (v2.2/v1.2): was prev_bottom - 10, where the -10 cancelled
			-- out text box padding. Now +0, which adds 10 pt of visible gap (roughly
			-- doubling it, per Nate). Raise section_offset for more space.
			set section_offset to 0
			set target_top to prev_bottom + section_offset
			set target_bottom to target_top + content_height
			if target_bottom ≤ 1000 then
				set shift_y to target_top - current_top
				tell application "Keynote"
					tell slide i of theDoc
						set items_to_delete to {}
						set all_tbs to every text item
						repeat with tb in all_tbs
							try
								set tb_pos to position of tb
								set tb_x to item 1 of tb_pos
								set tb_y to item 2 of tb_pos
								if (tb_x > 700 and tb_y > 950) or tb_x < 0 or tb_x > 765 or tb_y < 0 or tb_y > 1000 then
									set end of items_to_delete to tb
								end if
							end try
						end repeat
						repeat with j from (count of items_to_delete) to 1 by -1
							delete item j of items_to_delete
						end repeat
						set items_to_delete to {}
						set all_imgs to every image
						repeat with img in all_imgs
							try
								set img_pos to position of img
								set img_x to item 1 of img_pos
								set img_y to item 2 of img_pos
								if img_x < 0 or img_x > 765 or img_y < 0 or img_y > 1000 then
									set end of items_to_delete to img
								end if
							end try
						end repeat
						repeat with j from (count of items_to_delete) to 1 by -1
							delete item j of items_to_delete
						end repeat
						set items_to_delete to {}
						set all_shps to every shape
						repeat with shp in all_shps
							try
								set shp_pos to position of shp
								set shp_x to item 1 of shp_pos
								set shp_y to item 2 of shp_pos
								if shp_x < 0 or shp_x > 765 or shp_y < 0 or shp_y > 1000 then
									set end of items_to_delete to shp
								end if
							end try
						end repeat
						repeat with j from (count of items_to_delete) to 1 by -1
							delete item j of items_to_delete
						end repeat
					end tell
				end tell
				tell application "Keynote"
					tell slide i of theDoc
						set all_tbs to every text item
						repeat with tb in all_tbs
							try
								set tb_pos to position of tb
								set position of tb to {item 1 of tb_pos, (item 2 of tb_pos) + shift_y}
							end try
						end repeat
						set all_imgs to every image
						repeat with img in all_imgs
							try
								set img_pos to position of img
								set position of img to {item 1 of img_pos, (item 2 of img_pos) + shift_y}
							end try
						end repeat
						set all_shps to every shape
						repeat with shp in all_shps
							try
								set shp_pos to position of shp
								set position of shp to {item 1 of shp_pos, (item 2 of shp_pos) + shift_y}
							end try
						end repeat
					end tell
				end tell
				tell application "Keynote"
					activate
					set current slide of theDoc to slide i of theDoc
				end tell
				delay 0.1
				tell application "System Events"
					keystroke "a" using command down
					delay 0.1
					keystroke "c" using command down
					delay 0.1
				end tell
				tell application "Keynote"
					activate
					set current slide of theDoc to slide (i - 1) of theDoc
				end tell
				delay 0.1
				tell application "Keynote"
					activate
				end tell
				tell application "System Events"
					keystroke "v" using command down
					delay 0.1
				end tell
				tell application "Keynote"
					tell slide (i - 1) of theDoc
						set pgnums_to_delete to {}
						set found_first to false
						set all_tbs to every text item
						repeat with tb in all_tbs
							try
								set tb_pos to position of tb
								set tb_x to item 1 of tb_pos
								set tb_y to item 2 of tb_pos
								if tb_x > 700 and tb_y > 950 then
									if found_first then
										set end of pgnums_to_delete to tb
									else
										set found_first to true
									end if
								end if
							end try
						end repeat
						repeat with j from (count of pgnums_to_delete) to 1 by -1
							delete item j of pgnums_to_delete
						end repeat
					end tell
					delete slide i of theDoc
				end tell
				set current_end to current_end - 1
			else
				set i to i + 1
			end if
		else
			set i to i + 1
		end if
	end repeat
	
	-- === Add Re-Inspection label to all visible slides in range ===
	-- Range: slide 1 through one slide past the last slide containing a 200x267 image.
	-- Skips hidden slides. Places a width-80 label image at x=680, y=7 on each.
	-- the label image: next to the report, else the PRIMARY starter folder,
	-- else the TEMPLATE folder on the Desktop, else next to this script
	set label_path to folderPath & "/Arrows/Re-Inspection_Label.png"
	set label_candidates to {label_path, (POSIX path of (path to home folder)) & "Library/CloudStorage/Dropbox-BEAREngineering/CA Completed Inspections/CA - Insp - Starter Folder - PRIMARY - MAKE A COPY DO NOT EDIT/Arrows/Re-Inspection_Label.png", (POSIX path of (path to desktop folder)) & "DS - Insp - TEMPLATE/Arrows/Re-Inspection_Label.png"}
	try
		set end of label_candidates to (do shell script "dirname " & quoted form of (POSIX path of (path to me))) & "/Arrows/Re-Inspection_Label.png"
	end try
	repeat with cand in label_candidates
		if (do shell script "test -f " & quoted form of (contents of cand) & " && echo yes || echo no") is "yes" then
			set label_path to contents of cand
			exit repeat
		end if
	end repeat
	set label_file to POSIX file label_path
	
	-- Find the last slide (absolute index) containing a 200x267 image
	set last_overview_slide to 1
	tell application "Keynote"
		set total_slides to count of slides of theDoc
		repeat with s from 1 to total_slides
			if skipped of slide s of theDoc is false then
				tell slide s of theDoc
					repeat with img in (every image)
						set img_w to width of img
						set img_h to height of img
						if my near_size(img_w, img_h, 200, 267) then
							set last_overview_slide to s
							exit repeat
						end if
					end repeat
				end tell
			end if
		end repeat
	end tell
	
	-- Label end is one slide past last_overview_slide (next visible slide after it).
	-- Falls back to last_overview_slide itself if no visible slide follows.
	set label_end_slide to last_overview_slide
	tell application "Keynote"
		set total_slides to count of slides of theDoc
		repeat with s from (last_overview_slide + 1) to total_slides
			if skipped of slide s of theDoc is false then
				set label_end_slide to s
				exit repeat
			end if
		end repeat
	end tell
	
	-- Place label on each visible slide from 1 through label_end_slide
	tell application "Keynote"
		repeat with s from 1 to label_end_slide
			if skipped of slide s of theDoc is false then
				tell slide s of theDoc
					set new_label_img to make new image with properties {file:label_file}
					set width of new_label_img to 80
					set position of new_label_img to {680, 7}
				end tell
			end if
		end repeat
	end tell
	
end if
