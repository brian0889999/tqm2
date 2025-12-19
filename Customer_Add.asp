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
	SQLSTR = "SELECT * FROM CUSTOMER WHERE UNIQID=" & UNIQID
	rs.Open SQLSTR,Objconn,3,1
		IF rs.recordcount > 0 Then
			CUSTID = rs("CUSTID")
			CUSTNM = rs("CUSTNM")
			LoginID = rs("LoginID")
			LoginPW = rs("LoginPW")
			r_flag = " readonly "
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
		<Form action="Customer_Add_do.asp" method="post" name="theForm">
		<TR>
			<TD colspan="2" align="center" bgcolor="#FFFFCC" ><span class="pageName"><B><%IF act="add" Then%>新增<%ELSE%>修改<%END IF%> 客戶資料</B></span></TD>
		</TR>
		<TR>
			<TD width="108" align="right"><span class="FormTitle">客戶編號*：</span></TD>
		  <TD width="552" align="left"><Input type="text" name="CUSTID" size="20" maxlength="20" value="<%=CUSTID%>" class="FormText" <%=r_flag%>> (可輸入 統一編號 或 電話 不可重複)
		  </TD>
		</TR>

		<TR>
			<TD width="108" align="right"><span class="FormTitle">客戶名稱*：</span></TD>
		  <TD width="552" align="left"><Input type="text" name="CUSTNM" size="20" value="<%=CUSTNM%>" class="FormText">
		  </TD>
		</TR>

		<TR>
			<TD width="108" align="right"><span class="FormTitle">客戶登入ID*：</span></TD>
		  <TD width="552" align="left"><Input type="text" name="LoginID" size="15" value="<%=LoginID%>" class="FormText">
		  </TD>
		</TR>
		<TR>
			<TD width="108" align="right"><span class="FormTitle">客戶登入PW*：</span></TD>
		  <TD width="552" align="left"><Input type="text" name="LoginPW" size="15" value="<%=LoginPW%>" class="FormText">
		  </TD>
		</TR>
        
		<TR>
			<TD colspan="2" align="center">
				<Input type="hidden" name="UNIQID" value="<%=UNIQID%>">
                <Input type="hidden" name="oldCustID" value="<%=CUSTID%>">
                <Input type="hidden" name="searchKey" value="<%=Request("searchKey")%>">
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
