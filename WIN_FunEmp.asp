<!--#include file="inc/Common.asp"-->
<!--#include file="inc/Func.asp"-->
<%
funNM = RequesT("funNM")
icnt = RequesT("icnt")
SEARCH_STR = RequesT("SEARCH_STR")
%>

<Script>
window.focus();
</Script>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head>
<meta http-equiv="Content-Type" content="text/html; charset=big5" />
<title>查詢人員</title>
<link rel="stylesheet" type="text/css" href="Style/gs.css">
</head>
<style type="text/css">
<!--
@import url("style/DIS.css");
-->
</style>

<body>
<Table width="470" border="0" cellpadding="0" cellspacing="0" style="margin:5px;">
<TR>
	<TD width="3"><Img src="Images/l1_corner.gif" ></TD>
	<TD background="Images/t_border.gif" width="394"></TD>
	<TD width="3"><Img src="Images/r1_corner.gif" ></TD>
</TR>
<TR>
	<TD background="Images/l_border.gif" width="3" height="30"><Img src="Images/1px.gif" width="3"></TD>
	<TD width="394" valign="middle">
	<Table width="454" cellpadding="0" cellspacing="0" border="0">
		<Form name="theForm" action="WIN_FunEmp.asp" method="get">
		<TR>
			<TD width="10"><Img src="Images/1px.gif" width="10" height="1"></TD>
			<TD width="374">
<Font class="bodyText">請輸入員工編號或姓名：<Input name="SEARCH_STR" type="text" style="width:120px;" class="FormText" value="<%=SEARCH_STR%>">&nbsp;<Img src="Images/search.gif" align="absmiddle" class="MenuIcon" onClick="document.theForm.submit();"></font>
            </TD>
			<TD width="10"><Img src="Images/1px.gif" width="10" height="1"></TD>
		</TR>
		<Input type="hidden" name="funNM" value="<%=Request("funNM")%>">
		<Input type="hidden" name="icnt" value="<%=Request("icnt")%>">
		</Form>
	</Table>
	</TD>
	<TD background="Images/r_border.gif" width="3"><Img src="Images/1px.gif" width="3"></TD>
</TR>
<TR>
	<TD background="Images/l_border.gif" width="3" ><Img src="Images/1px.gif" width="3"></TD>
	<TD valign="top"></TD>
	<TD background="Images/r_border.gif" width="3"><Img src="Images/1px.gif" width="3"></TD>
</TR>
<TR>
	<TD width="3"><Img src="Images/l_corner.gif" width="3"></TD>
	<TD background="Images/b_border.gif"></TD>
	<TD width="3"><Img src="Images/R_corner.gif" width="3"></TD>
</TR>
</Table>

<%
IF Request("SEARCH_STR")&"">""  Then


QuerySTR = " AND (empno like '%"&Request("SEARCH_STR")&"%' " & _
				"OR empnm like '%"&Request("SEARCH_STR")&"%')  "


SQLSTR ="select * from " & _
		"vw_HRMembers " & _
		"where 1=1 " & _
		QuerySTR & _
		"ORDER by empnm "
		

'response.write SQLSTR
		
rs.Open SQLSTR,Objconn,3,1
	IF rs.recordcount > 0 Then
		'response.write "&nbsp;&nbsp;<Font class='bodyText'>關鍵字：<Strong>"&Request("SEARCH_STR")&"</Strong></font>"
		response.write "<Table width=""470"" border=""0"" cellpadding=""0"" cellspacing=""2"" style=""margin:5px;"">"
		response.write "<Thead>"
		response.write "<TR>"
		response.write "<TD></TD>"
		response.write "<TD>職稱</TD>"
		response.write "<TD>員編</TD>"
		response.write "<TD>姓名</TD>"
		response.write "</TR>"
		response.write "</thead>"
		response.write "<Tbody>"

		rs.MoveFirst
		Do while NOt rs.eof
			n=n+1
			IF (n mod 2)=0 Then
				bgcolor="#DDDDDD"
			ELSE
				bgcolor="#FFFFFF"
			End IF
			
			chkstr = trim(rs("empno"))
			chkstr = chkstr & "@#@" &trim(rs("empnm"))
			chkstr = chkstr & "@#@" &trim(rs("tilno"))
			chkstr = chkstr & "@#@" &trim(rs("tilnm"))
			
			response.write "<TR bgcolor='"&bgcolor&"'>"
			response.write "<TD><Input type='radio' name='person_ch' value='"&chkstr&"' onclick='doSelect(this.value)' "&dispstr&"></TD>"
			response.write "<TD>"&rs("tilnm")&"</TD>"
			response.write "<TD>"&rs("empno")&"</TD>"
			response.write "<TD>"&rs("empnm")&"</TD>"
			response.write "</TR>"
			rs.MoveNext
		Loop
		response.write "</Tbody>"
		response.write "</Table>"
	ELSE
		response.write "<br><center>系統無相關 人員 資料，請重新查詢。</center>"
	END IF
rs.Close
	
End IF
%>

</body>
</html>
<!--#include file="inc/Close_Connection.asp"-->
<Script>
function doSelect(str){
	//alert(str+","+str2);
	<%IF icnt&"">"" Then%>
	opener.<%=FunNM%>('<%=icnt%>',str);
	<%ELSE%>
	opener.<%=FunNM%>(str);
	<%ENd IF%>
	window.close();
}
</Script>