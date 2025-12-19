<Table border="0" cellpadding="0" cellspacing="0" width="100%">
<TR>
	<TD height="25" width="100%">
<%
'次選單部分
'response.write ParentID

IF ParentID="" Then
	ParentID = GetFieldValue("PAGES","Page_URL='"&Request("p")&"'","Parent_ID")
	'ParentID = 0
	IF ParentID&""="" Then
		ParentID = 0
	End IF
End IF

'response.write session("tab")
'response.write session("subtab")



SQLSTR =	"SELECT * FROM VW_PAGE_AUTH WHERE GROUP_ID="&Session("GROUP_ID")&" AND PARENT_ID=" & ParentID & " " & _
			"ORDER BY SORT_ID "
rs.Open SQLSTR,Objconn,3,1
	%>

	<%
	IF rs.recordcount > 0 Then
		rs.MoveFirst
		Do while not rs.EOF
			icount_sub = icount_sub + 1
			IF Request("subtab")="" Then
				IF UCASE(trim(Request("p"))) = UCASE(trim(rs("Page_URL"))) Then
					bgColor = "acd4df"
				ELSE
					bgColor = "FFFFFF"
				End IF
			ELSE
				IF cint(Session("subtab")) = icount_sub Then
					bgColor = "acd4df"
				ELSE
					bgColor = "FFFFFF"
				End IF
			End IF
			IF rs("NEW_WIN")&""="" Then
				newwin = 0
			ELSE
				newwin = 1
			END IF

			%>
			<span style="display:inline-block;margin-right:5px;background-color:#<%=bgColor%>;">
            &nbsp;<A href="#" title="<%=rs("Page_Title")%>" onclick="funredirect('<%=rs("Page_URL")%>',<%=newwin%>,<%=icount_sub%>);"><%=rs("Page_Title")%></a>&nbsp;
            </span>
			<%
			rs.MoveNext
		Loop
	ELSE
		%>
		
		<%
	End IF
%>
	<td width="20"></td>
</TR>
<TR >
	<TD bgcolor="#CCCCCC" colspan="2"><Img src="Images/1px.gif"></TD>
</TR>
</Table>
<Script>
function addFavorite(p){
	if(window.confirm("您確定要將此頁設定為登入的首頁?!")){
		$.ajax({
			url: "inc/addFavorite.asp",
			dataType : "html",
			data: "p="+escape(p),
			type: "POST",
			error: function() {
				alert("error");
			
			},
			success: function(msg){
				alert(msg);
			}
		});
	}	
}

function funredirect(pageurl,newwin,subtab){
	if(newwin==1){
		var newwinform = eval("document.NEWWINFORM");
		newwinform.transurl.value=pageurl+".asp";
		newwinform.submit();
		return false;
	}
	else
	{
		window.location = "index.asp?p="+pageurl+"&subtab="+subtab;
	}
}


</Script>