<!--#include file="inc/Common.asp"-->
<!--#include file="inc/Func.asp"-->
<style type="text/css">
<!--
@import url("style/DIS.css");
-->
</style>

<%
Response.Charset="BIG5"
act="edit"
SQLSTR = "SELECT * FROM Members WHERE Login_Id='"&Session("UID")&"'"
rs.Open SQLSTR,Objconn,3,1
IF rs.recordcount > 0 Then
	Login_PW = rs("Login_PW")
	Login_ID = rs("Login_ID")
	Phone_No = rs("Phone_No")
	Email = rs("Phone_Email")
ELSE
	response.write "<script>alert('目前沒有該筆資料!!');history.back();</script>"	
	response.end
End IF
rs.Close

set rs2 = Server.CreateObject("ADODB.RecordSet")
set rs3 = Server.CreateObject("ADODB.RecordSet")




%>
<Table width="100%" align="center" cellpadding="0" cellspacing="0">
<TR>
	<TD height="20"></TD>
</TR>
<TR>
	<TD>
	<Table align="center" width="680" cellpadding="2" cellspacing="2" border="1">	
		<Form action="Change_PW_Do.asp" method="post" name="theForm" onsubmit="return Formcheck();">
		<TR>
			<TD colspan="2" align="center" bgcolor="#FFFFCC" ><span class="pageName"><B>修改 個人資訊</B></span></TD>
		</TR>
		<TR>
			<TD width="112" align="right"><span class="FormTitle">原登入帳號*：</span></TD>
		  <TD width="548" align="left"><Input type="hidden" name="OLD_ID" value="<%=Login_ID%>"><%=Login_ID%></TD>
		</TR>
		<TR>
			<TD width="112" align="right"><span class="FormTitle">新登入帳號*：</span></TD>
		  <TD width="548" align="left"><Input type="text" name="NEW_ID" class="FormText" size="20" value="<%=Login_ID%>"></TD>
		</TR>
        
		<TR>
			<TD width="112" align="right"><span class="FormTitle">原登入密碼*：</span></TD>
		  <TD width="548" align="left"><Input type="Password" name="OLD_PW" class="FormText" size="20">
</TD>
		</TR>
		<TR>
			<TD width="112" align="right"><span class="FormTitle">新登入密碼：</span></TD>
		  <TD width="548" align="left"><Input type="Password" name="NEW_PW" class="FormText" size="20"></TD>
		</TR>
		<TR>
			<TD width="112" align="right"><span class="FormTitle">再確認一次：</span></TD>
		  <TD width="548" align="left"><Input type="Password" name="NEW_PW_confirm" class="FormText" size="20"></TD>
		</TR>
		<TR>
			<TD width="112" align="right"><span class="FormTitle">連絡電話：</span></TD>
		  <TD width="548" align="left"><Input type="text" name="Phone_No" class="FormText" size="15"></TD>
		</TR>
		<TR>
			<TD width="112" align="right"><span class="FormTitle">電子郵件信箱：</span></TD>
		  <TD width="548" align="left"><Input type="text" name="Email" class="FormText" size="40"></TD>
		</TR>

		<TR>
			<TD colspan="2" align="center">
				<Input type="submit" value="&nbsp;送出&nbsp;">&nbsp;&nbsp;				
				<Input type="button" value="回上頁" onclick="history.back();">				
			</TD>
		</TR>
	</Form>
	</Table>
	</TD>
</TR>
<TR>
	<TD height="15"></TD>
</TR>
</Table>

<script>
function Formcheck(){
	if(document.theForm.OLD_PW.value==""||document.theForm.NEW_ID.value=="")
	{
		alert("所有*欄位都必須要填寫喔");
		return false;
	}
	if(document.theForm.NEW_PW.value!=""){
		if(document.theForm.NEW_PW.value!=document.theForm.NEW_PW_confirm.value)
		{
			alert("請再次確認密碼是否確認正確!!");
			document.theForm.NEW_PW_confirm.value="";
			return false;
		}
	}
	return true;
}
</script>
<!--#include file="inc/Close_Connection.asp"-->
