set TheWholeListText to ""
set OutputListText to ""
set ListOfEntries to {}
set ListOfEntriesWithoutExclamations to {}

tell application "Microsoft Word"
	set TheWholeListText to content of text object of active document
end tell

set OldDelimiters to AppleScript's text item delimiters
set AppleScript's text item delimiters to {return}

set ListOfEntries to text items of TheWholeListText



repeat with j from 1 to (count of ListOfEntries)
	if length of (item j of ListOfEntries as text) is greater than 0 then
		if character 1 of (item j of ListOfEntries as text) is not "!" then.   -- "!" is used as a shield for section headlines, dividing the various motifs into categories
			set end of ListOfEntriesWithoutExclamations to (item j of ListOfEntries as text)
		end if
	end if
end repeat



repeat with i from 1 to count of ListOfEntriesWithoutExclamations
	set item i of ListOfEntriesWithoutExclamations to "$" & i & " " & (item i of ListOfEntriesWithoutExclamations). -- Add the new number to the post, starting with a dollar sign.
end repeat

set OutputListText to ListOfEntriesWithoutExclamations as text

set AppleScript's text item delimiters to OldDelimiters

set the clipboard to OutputListText

tell application "Microsoft Word"
	create new document
	paste object text object of selection
end tell
