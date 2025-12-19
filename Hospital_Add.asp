<!--#include file="inc/Common.asp"-->
<!--#include file="inc/Func.asp"-->
<style type="text/css">
<!--
@import url("style/DIS.css");
-->
</style>

<%
Response.Charset="BIG5"
If Request("UNIQID")<>"" Then
	UNIQID=Request("UNIQID")
	act="edit"
	SQLSTR = "SELECT * FROM Hospital WHERE UNIQID=" & UNIQID
	rs.Open SQLSTR,Objconn,3,1
		IF rs.recordcount > 0 Then
			Hos_ID=rs("Hos_ID")
			Hos_Name = rs("Hos_Name")
		ELSE
			response.write "<script>alert('目前沒有該筆資料!!');history.back();</script>"	
			response.end
		End IF
	rs.Close
ELSE
	act = "add"
End IF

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
		<Form action="Hospital_Add_do.asp" method="post" name="theForm">
		<TR>
			<TD colspan="2" align="center" bgcolor="#FFFFCC" ><span class="pageName"><B><%IF act="add" Then%>新增<%ELSE%>修改<%END IF%> 合作醫院</B></span></TD>
		</TR>
		<TR>
			<TD width="113" align="right"><span class="FormTitle">醫院代號*：</span></TD>
		  <TD width="547" align="left"><Input type="text" class="FormText" size="20" name="HOS_ID" value="<%=Hos_ID%>">
          </TD>
		</TR>
		<TR>
			<TD width="113" align="right"><span class="FormTitle">醫院名稱*：</span></TD>
		  <TD width="547" align="left"><Input type="text" class="FormText" size="20" name="HOS_Name" value="<%=Hos_Name%>">
          </TD>
		</TR>
		<TR>
			<TD colspan="2" align="center">
				<Input type="hidden" name="UNIQID" value="<%=UNIQID%>">
				<Input type="hidden" name="act" value="<%=act%>">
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
<!--#include file="inc/Close_Connection.asp"-->
