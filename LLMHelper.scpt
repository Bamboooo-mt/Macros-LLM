-- LLMHelper.scpt
-- Обёртка для POST JSON через curl. Возвращает текст ответа.

on PostJSON(packed)
	-- packed: "<url>|||APIKEY|||<key>|||BODY|||<json>"
	set text item delimiters to "|||APIKEY|||"
	set parts1 to text items of packed
	if (count of parts1) is not 2 then return "ERR: bad packed format"
	set theURL to item 1 of parts1
	set rest1 to item 2 of parts1
	
	set text item delimiters to "|||BODY|||"
	set parts2 to text items of rest1
	if (count of parts2) is not 2 then return "ERR: bad packed format"
	set theKey to item 1 of parts2
	set theBody to item 2 of parts2
	
	set h1 to "-H 'Content-Type: application/json'"
	if theKey is not "" then
		set h2 to "-H 'Authorization: Bearer " & theKey & "'"
	else
		set h2 to ""
	end if
	
	set escBody to my shEscape(theBody)
	set escURL to my shEscape(theURL)
	
	set cmd to "curl -sS -X POST " & h1 & " " & h2 & " --data " & escBody & " " & escURL
	try
		set outText to do shell script cmd
	on error errText
		return "ERR: " & errText
	end try
	return outText
end PostJSON

on shEscape(s)
	set s to replaceText(s, "'", "'\\''")
	return "'" & s & "'"
end shEscape

on replaceText(theText, searchString, replaceString)
	set AppleScript's text item delimiters to searchString
	set theItems to text items of theText
	set AppleScript's text item delimiters to replaceString
	set theText to theItems as text
	set AppleScript's text item delimiters to ""
	return theText
end replaceText