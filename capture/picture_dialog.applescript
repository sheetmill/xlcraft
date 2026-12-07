-- Open a workbook (argument 1), insert pictures into its active sheet as a person does, save it as
-- argument 2 and close it. The rest of the arguments come in pairs: a cell, then an image's path.
-- For each: the cell selected, Insert > Picture > Place over Cells > Picture from File..., the
-- file dialog's Go to Folder (Command-Shift-G) with the path typed, Return, then Insert (Return).
-- Needs Accessibility for System Events. Alerts are off while it runs and restored on every exit.
on run argv
	set xlPath to item 1 of argv
	set xlCopy to item 2 of argv
	set xlName to do shell script "basename " & quoted form of xlPath
	set xlCopyName to do shell script "basename " & quoted form of xlCopy
	tell application "Microsoft Excel"
		set display alerts to false
		open workbook workbook file name xlPath update links do not update links
		set xlWb to workbook xlName
		activate object xlWb
		activate
	end tell
	try
		repeat with k from 3 to (count of argv) by 2
			set xlCell to item k of argv
			set img to item (k + 1) of argv
			tell application "Microsoft Excel" to select range xlCell of active sheet
			delay 1
			tell application "System Events" to tell process "Microsoft Excel"
				set frontmost to true
				set sub to menu 1 of menu item "Place over Cells" of menu 1 of menu item "Picture" of menu "Insert" of menu bar 1
				click menu item "Picture from File..." of sub
				delay 2
				keystroke "g" using {command down, shift down}
				delay 1
				keystroke img
				delay 1
				keystroke return
				delay 1
				keystroke return
			end tell
			delay 2
		end repeat
		tell application "Microsoft Excel"
			save workbook as xlWb filename xlCopy file format workbook normal file format
			close workbook xlCopyName saving no
			set display alerts to true
		end tell
	on error errMsg number errNum
		try
			tell application "System Events" to key code 53
			delay 0.5
			tell application "System Events" to key code 53
		end try
		tell application "Microsoft Excel"
			try
				close workbook xlName saving no
			end try
			try
				close workbook xlCopyName saving no
			end try
			set display alerts to true
		end tell
		error errMsg number errNum
	end try
	return "ok"
end run
