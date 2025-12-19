<%
IF Request("tab")="" Then
	IF Session("tab")="" Then
		Session("tab")=1
		Session("subtab")=1
	End IF
ELSE
	Session("tab")=Request("tab")
	Session("subtab")=1
END IF

IF Request("subtab")="" Then
	IF Session("subtab")="" Then
		Session("subtab")=1
	End IF
ELSE
	Session("subtab")=Request("subtab")
End IF


'response.write Session("subtab")

IF Request("pgid")&"">"" Then
	'取得第一個次選單。
	SQLSTR ="SELECT Top 1 * FROM VW_PAGE_AUTH WHERE GROUP_ID="&Session("GROUP_ID")&" AND PARENT_ID="&Request("pgid")&" AND PAGE_TYPE=0 " & _
			"ORDER BY SORT_ID "
	rs.open SQLSTR,Objconn,3,1
		IF rs.recordcount > 0 Then
			pageurl = rs("PAGE_URL")
		ELSE
			response.write "您沒有此區的權限!!"
		End IF
	rs.Close	
	response.Redirect "index.asp?p="&pageurl&"&subtab=1"		
	response.end
End IF



%>





<%
'主選單部分
SQLSTR =	"SELECT * FROM VW_PAGE_AUTH WHERE GROUP_ID="&Session("GROUP_ID")&" AND isnull(PARENT_ID,0)= 0 AND PAGE_TYPE=0 " & _
			"ORDER BY SORT_ID "
			
'response.write sqlstr
'response.end			
rs.Open SQLSTR,Objconn,3,1
	IF rs.recordcount > 0 Then
	%>
	<Table width="994" cellpadding="0" cellspacing="0" border="0" align="center">
		<TR>
	<%
		rs.MoveFirst
		Do while not rs.EOF
			icount = icount + 1
			IF Session("tab")="" Then
				IF UCASE(Request("p"))=UCASE(rs("PAGE_URL")) Then
					Session("tab") = icount
					ParentID = rs("Page_ID")
					PictName = rs("Page_Icon_On")
				ELSE
					PictName = rs("Page_Icon_Off")
				END IF
			ELSE
				IF cint(Session("tab")) = icount Then
					ParentID = rs("Page_ID")
					PictName = rs("Page_Icon_On")
				ELSE
					PictName = rs("Page_Icon_Off")
				End IF
			End IF
			%>
			<TD width="70" align="left"><A href="index.asp?p=topmenu&pgid=<%=rs("Page_ID")%>&tab=<%=icount%>"><img src="Images/<%=PictName%>" border="0" alt="<%=rs("Page_Title")%>"></a></Font></TD>
			<%
			rs.MoveNext
		Loop
		width = 994 - 140 - icount*70
	%>
		<TD width="<%=width%>" align="right">
		<!--即時顯示Bar-->
		<Div id="TopTips" style="text-align:right;">
		</Div>
		<!--即時顯示Bar-->		
		</TD>
		<TD width="110" align="center">登入人員：<Strong><%=Session("UName")%></strong>&nbsp;&nbsp;</TD>
		<TD width="30" align="center">
        <Img src="Images/logout.gif" alt="登出" class="MenuIcon" onclick="window.location='index.asp?logout=True';">
        </TD>
		</TR>
	</Table>
	<%
	ELSE
		%>
		<Script>alert("您尚未有任何瀏覽頁面的權限!!請重新登入，謝謝!!");window.location="Default.asp";</Script>
		<%
		response.end
	End IF
rs.Close
%>


