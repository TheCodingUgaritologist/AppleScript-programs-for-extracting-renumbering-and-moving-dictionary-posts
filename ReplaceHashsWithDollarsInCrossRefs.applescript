set TheRenumbersText to ""
set TheListOfRenumbers to {}
set PostStructList to {}


set OldDelimiters to AppleScript's text item delimiters

tell application "Microsoft Word"
	display dialog "Skriv namnet på bokdokumentet" default answer ""
	set BookDocument to document (text returned of result)
	display dialog "Skriv namnet på omnumreringslistedokumentet" default answer ""
	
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
		set end of PostStructList to CurrentPostStructTemp
	end if
end repeat

tell application "Microsoft Word"
	activate object BookDocument
	
	-- Sök i huvudtexten!
	
	set OurSearchObject to find object of selection
	
	repeat with j from 1 to (count of PostStructList)
		set CurrDollar to DollarNummer of item j of PostStructList
		set CurrHashtag to HashtagNummer of item j of PostStructList
		
		set selection start of selection to 0
		set selection end of selection to 0
		
		tell OurSearchObject
			clear formatting
			set forward to true
			set content to CurrHashtag
			set wrap to find stop
			set match wildcards to false
		end tell
		
		repeat
			set TheSearch to execute find OurSearchObject
			
			if TheSearch is true then
				
				set HittadRangeStart to selection start of selection
				set HittadRangeSlut to selection end of selection
				set StaelleAttLetaVidareFraan to selection end of selection
				
				set TecknetEfter to create range BookDocument start HittadRangeSlut end (HittadRangeSlut + 1)
				
				if content of TecknetEfter is not in "0123456789abcd" then
					set EnskiltHashNummer to true
				else
					set EnskiltHashNummer to false
				end if
				
				
				if EnskiltHashNummer is true then
					
					
					set PossibleDollarStart to HittadRangeStart - 1 - (length of CurrDollar)
					set PossibleDollarRange to create range BookDocument start PossibleDollarStart end HittadRangeStart
					
					if CurrDollar is in content of PossibleDollarRange then
						set RangeAttTaBort to (create range BookDocument start HittadRangeStart - 1 end HittadRangeSlut)
						delete RangeAttTaBort
						set StaelleAttLetaVidareFraan to HittadRangeStart - 1
					else
						set RangeAttByta to create range BookDocument start HittadRangeStart end HittadRangeSlut
						set content of RangeAttByta to CurrDollar
						set StaelleAttLetaVidareFraan to end of content of RangeAttByta
					end if
					
					
				end if
				
				set selection start of selection to StaelleAttLetaVidareFraan
				set selection end of selection to StaelleAttLetaVidareFraan
				
				
			else
				exit repeat
			end if
		end repeat
		
	end repeat
	
	
	-- sök i fotnoter också!
	
	repeat with fotnot_j from 1 to (count of PostStructList)
		set CurrDollar to DollarNummer of item fotnot_j of PostStructList
		set CurrHashtag to HashtagNummer of item fotnot_j of PostStructList
		
		set FotNotsRange to get story range BookDocument story type footnotes story
		set FotNotSearchObject to find object of FotNotsRange
		
		tell FotNotSearchObject
			clear formatting
			set match wildcards to true
			set forward to true
			set wrap to find stop
			set content to CurrHashtag & "([!0-9a-d])"
		end tell
		
		execute find FotNotSearchObject replace with (CurrDollar & "\\1") replace replace all
		
	end repeat
	
	
	
end tell

set AppleScript's text item delimiters to OldDelimiters

-- Pseudokonstruktor för strukturen som håller ett rubriknamn med nummer i båda systemen
on new_EntryStruct(x, y, z)
	return {DollarNummer:x, HashtagNummer:y, PostNamn:z}
end new_EntryStruct
