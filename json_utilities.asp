
<%
Function RemoveCR(strText)
	strText = Replace(strText,chr(13),"")
	strText = Replace(strText,chr(10),"")
	strText = Replace(strText,vbCrLf ,"VISUALBASIC")
	strText = Replace(strText,"""" ,"&quot;")
	strText = Replace(strText,"	" ," ")
	RemoveCR = strText
End Function

function json_attr(name,value,comma)
	if is_json_url_encoded then
		json_attr =  """"&name&""":"""&Server.URLEncode(value)&""""
	else
		json_attr =  """"&name&""":"""&value&""""
	end if
	if comma  then
		json_attr = json_attr & ","
	end if
end function

function json_field_attr(fieldName, dictionery,comma )
	data = dictionery(fieldName)
	if isNull(data) then
		data =""
	end if
	data = replace(data, """","&quot;" )
	data = RemoveCR(data)
	json_field_attr = json_attr(fieldName,data,comma)

end function 

function json_from_row(fields_array, dictionery)
	dim json, i, is_comma
	json = "{"
	for i = 0 to ubound(fields_array)
		is_comma = (i < ubound(fields_array) )
		json = json & json_field_attr(fields_array(i), dictionery,is_comma )
	Next
	json = json & "}"
	json_from_row = json
end function

function json_from_record(fields_array, record)
	dim json
	json = "["
    do until record.eof
        json = json & json_from_row(fields_array, record)
        record.moveNext
        if not record.eof then
            json = json & ","
        end if
    loop 
    json = json & "]"
    json_from_record = json
end function
%>
