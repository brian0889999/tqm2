<!DOCTYPE HTML>
<html>
<head>
<meta http-equiv="Content-Type" content="text/html; charset=big5" />
<title>臺北市政府消防局 - 救護資料管理系統</title>
<link rel="stylesheet" href="style/DIS.css" type="text/css" />
</head>
<%
IF Request("surl")&"">"" AND Session("UID")&"">"" Then
	response.redirect Request("surl")
End IF
%>
<body>
<br>
<br>
<br>
<br>
<br>
<br>
<Table width="488" border="0" cellpadding="0" cellspacing="0" align="center" background="images/login.gif">
	<TR>
		<TD height="125" valign="top">&nbsp;</TD>
	</TR>
	<TR>
		<TD height="137" valign="top">
		<Table width="300" align="center" cellpadding="0" cellspacing="0" class="bodytext" >
			<Form action="Do_Login.asp" method="post" Name="theForm">
			<TR>
				<TD align="left" >&nbsp;</TD>
			</TR>
			<TR>
				<TD align="left" >帳　　　號：<Input type="text" Name="MEMB_ID" class="FormText" value=""></TD>
			</TR>
			<TR>
				<TD align="left" >&nbsp;</TD>
			</TR>			
			<TR>
				<TD align="left" >密　　　碼：<Input type="password" Name="PassWord" class="FormText" value="">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<Input type="submit" value="&nbsp;登&nbsp;&nbsp;入&nbsp;" class="FormText" ></TD>
			</TR>
			<Input type="hidden" name="transurl" value="<%=Request("surl")%>">
			</Form>
		</Table>
		</TD>
	</TR>
		<TR>
		<TD height="15" valign="top">&nbsp;</TD>
	</TR>
</Table>
</body>
</html>
