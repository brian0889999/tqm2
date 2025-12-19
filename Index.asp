<%Response.Charset="BIG5"%>
<!--#include File="inc/Common.asp"-->
<!--#include File="inc/SetVar.asp"-->
<!--#include File="inc/Func.asp"-->
<html>
<head>
<meta http-equiv="content-type" content="text/html; charset=big5">
<title>臺北市政府消防局 - 救護資料管理系統</title>
</head>
<link rel="stylesheet" type="text/css" href="Style/GS.css">
<Script src="js/Jquery.js"></Script>
<Script src="js/jquery.form.js"></Script>
<Script src="js/MyJs.js"></Script>
<!--
<body oncontextmenu="return false" ondragstart="return false" onselectstart ="return false" onselect="document.selection.empty()" oncopy="document.selection.empty()" onbeforecopy="return false" >
-->
<body bgcolor="#FFFFFF">
<A name="top"></a>
<table cellspacing="0" cellpadding="0" width="1004" border="0" align="center">
  <tr>
    <td colspan="3" >
	<!--#include file="Header.asp"-->
	</td>
  </tr>
  <tr>
    <td height="10" colspan="3">
	<Table width="1004" cellpadding="0" cellspacing="0" border="0">
		<TR>
			<TD width="5"><Img src="Images/1px.gif" width="5" height="1"></TD>
			<TD width="994">
			<!--#include file="TopMenu.asp"-->
			</TD>
			<TD width="5"><Img src="Images/1px.gif" width="5" height="1"></TD>
		</TR>
	</Table>
	</td>
  </tr>
  <tr>
  	<td width="5"><div style="width:5px;"></div></td>
	<td valign="top" border="0" width="994" >
	
<Table width="994" border="0" cellpadding="0" cellspacing="0">
<TR>
	<TD width="3"><Img src="Images/l1_corner.gif" ></TD>
	<TD background="Images/t_border.gif" width="988"></TD>
	<TD width="3"><Img src="Images/r1_corner.gif" ></TD>
</TR>
<TR>
	<TD background="Images/l_border.gif" width="3" height="30"><Img src="Images/1px.gif" width="3"></TD>
	<TD width="988" valign="middle">
	<Table width="988" cellpadding="0" cellspacing="0" border="0">
		<TR>
			<TD width="10"><Img src="Images/1px.gif" width="10" height="1"></TD>
			<TD width="968">
			<!--#include file="SubMenu.asp"-->
			</TD>
			<TD width="10"><Img src="Images/1px.gif" width="10" height="1"></TD>
		</TR>
	</Table>
	</TD>
	<TD background="Images/r_border.gif" width="3"><Img src="Images/1px.gif" width="3"></TD>
</TR>
<TR>
	<TD background="Images/l_border.gif" width="3" height="430"><Img src="Images/1px.gif" width="3"></TD>
	<TD valign="top"><%Server.Execute(MainPage&".asp")%></TD>
	<TD background="Images/r_border.gif" width="3"><Img src="Images/1px.gif" width="3"></TD>
</TR>
<TR>
	<TD width="3"><Img src="Images/l_corner.gif" width="3"></TD>
	<TD background="Images/b_border.gif"></TD>
	<TD width="3"><Img src="Images/R_corner.gif" width="3"></TD>
</TR>
</Table>

	</td>
	<td width="5"><div style="width:5px;"></div></td>

  </tr>
  <tr>
    <td height="10">
	</td>
  </tr>
</table>
</body>
</html>

<Script>
keepsession();

function keepsession(){
	$.ajax({
		url: "inc/keepsession.asp",
		dataType : "html",
		type: "POST",
		error: function() {},
		success: function(msg){
		}
	});

	t=setTimeout("keepsession()",60000);
}
</Script>
