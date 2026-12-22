-- Detta script förutsätter att vi har dels den extraherade, numrerade listan och dels motivdokumentet med dollarnummer insatta; början av programmet är identiskt med dollarnummerskriptet på många sätt, vilket är helt medvetet – det handlar om att åter bygga upp listan på strukter som beskriver numren och titlarna. Men sedan händer det annat :-)

set TheRenumbersText to ""
set TheListOfRenumbers to {}
set TheListOfPostStructs to {}


set OldDelimiters to AppleScript's text item delimiters

tell application "Microsoft Word"
	display dialog "Skriv namnet på motivlexikondumentet" default answer ""
	set LexiconDocument to document (text returned of result)
	display dialog "Skriv namnet på omnumnreringslistedokumentet" default answer ""
	set RenumbersListDocument to document (text returned of result)
	
	set TheRenumbersText to content of text object of RenumbersListDocument
end tell

set AppleScript's text item delimiters to {return}

set TheListOfRenumbers to the text items of TheRenumbersText


-- Gå igenom listan på omnumrerade och extrahera de två numren samt texten, och lägg i strukter i lista

set AppleScript's text item delimiters to {space}

repeat with j in TheListOfRenumbers
	
	set CurrentPost to j
	if length of CurrentPost as text is greater than 0 then
		set CurrentDollarTemp to text item 1 of CurrentPost -- extragerar dollarnumret ur posten
		set CurrentHashtagTemp to text item 2 of CurrentPost -- extraherar #-numret ur posten
		set CurrentPostNamnTemp to (text items 3 thru -1 of CurrentPost) as text -- extraherar postnamnet
		set CurrentPostStructTemp to new_EntryStruct(CurrentDollarTemp, CurrentHashtagTemp, CurrentPostNamnTemp) -- skapar strukt av dessa
		set end of TheListOfPostStructs to CurrentPostStructTemp
	end if
end repeat


-- Nu börjar själva den nya kopieringsdelen!
tell application "Microsoft Word"
	set OutputDocument to make new document
	
	repeat with k from 1 to (count of TheListOfPostStructs)
		activate object LexiconDocument
		
		select (create range LexiconDocument start 0 end 0)
		
		set CurrDollarToLookFor to dollarNummer of item k of TheListOfPostStructs
		
		
		set DollarStartFindObject to find object of selection
		tell DollarStartFindObject
			clear formatting
			set match wildcards to false
			set content to CurrDollarToLookFor & " #"
			
			set wrap to find stop
		end tell
		
		set DollarStartFound to execute find DollarStartFindObject
		
		if DollarStartFound is true then
			set StartPosition to selection start of selection
			
			
		else
			display dialog "Not found (dollarstart): " & CurrDollarToLookFor
		end if
		
		
		select (create range LexiconDocument start (StartPosition + 1) end (StartPosition + 1))
		set DollarEndFindObject to find object of selection
		tell DollarEndFindObject
			clear formatting
			set match wildcards to true
			set content to "\\$[0-9]@ #"
			set wrap to find stop
		end tell
		set DollarEndFound to execute find DollarEndFindObject
		
		if DollarEndFound is true then
			set EndPosition to selection start of selection
		else
			set EndPosition to end of content of text object of LexiconDocument
		end if
		
		
		set RangeToCopy to create range LexiconDocument start StartPosition end EndPosition
		
		
		set OutputEnd to (end of content of text object of OutputDocument) - 1
		set OutputRange to create range OutputDocument start OutputEnd end OutputEnd
		
		
		set formatted text of OutputRange to formatted text of RangeToCopy
		
		
	end repeat
	
end tell

set AppleScript's text item delimiters to OldDelimiters


-- Pseudokonstruktor för strukturen som håller ett rubriknamn med nummer i båda systemen
on new_EntryStruct(x, y, z)
	return {dollarNummer:x, hashtagNummer:y, postNamn:z}
end new_EntryStruct
