-- BEAR Keynote Tools: double-click to work on the Keynote report that is open.
-- This app only finds and starts the program file
-- ("Program Files/BEAR Keynote Tools engine.scpt" next to the app, or the
-- copy inside the app). The program can then be updated without touching
-- the app, so macOS keeps the permissions it was given.
-- Nothing is stored in the app (it lives in Dropbox and is shared): the
-- work is in a handler, so no run state is saved back into the app.

on run
	my start_tools()
end run

on start_tools()
	set appPath to POSIX path of (path to me)
	if appPath ends with "/" then set appPath to text 1 thru -2 of appPath
	set baseDir to do shell script "dirname " & quoted form of appPath
	set enginePath to ""
	repeat with c in {baseDir & "/Program Files/BEAR Keynote Tools engine.scpt", appPath & "/Contents/Resources/Program Files/BEAR Keynote Tools engine.scpt"}
		try
			do shell script "test -f " & quoted form of (contents of c)
			set enginePath to contents of c
			exit repeat
		end try
	end repeat
	if enginePath is "" then
		display dialog "BEAR Keynote Tools can't find its program file. It should be in the \"Program Files\" folder next to the app." buttons {"OK"} default button "OK" with title "BEAR Keynote Tools" with icon stop
		return
	end if
	try
		set E to load script (POSIX file enginePath)
	on error errMsg
		display dialog "BEAR Keynote Tools couldn't open its program file (if it's in Dropbox, it may still be downloading):" & return & return & errMsg buttons {"OK"} default button "OK" with title "BEAR Keynote Tools" with icon stop
		return
	end try
	try
		E's app_main(do shell script "dirname " & quoted form of enginePath)
	on error errMsg number errNum
		if errNum is not -128 then
			display dialog "Something went wrong:" & return & return & errMsg & return & return & "It stopped there. Cmd-Z in Keynote undoes what it changed." buttons {"OK"} default button "OK" with title "BEAR Keynote Tools" with icon caution
		end if
	end try
end start_tools
