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
	SQLSTR = "SELECT * FROM Members WHERE UNIQID=" & UNIQID
	rs.Open SQLSTR,Objconn,3,1
		IF rs.recordcount > 0 Then
			ENABLE_FLAG=rs("ENABLE_FLAG")
			IF ENABLE_FLAG=1 Then
				ENABLE = " checked "
			ELSE
				ENABLE1 = " checked "
			END IF
			Group_Auth = rs("Group_Auth")
			Group_NM = rs("Group_NM")
			SORT_ID = rs("SORT_ID")

			DATA_RANGE = rs("DATA_RANGE")
			IF DATA_RANGE&"">"" Then
				DATA_RANGEArray = split(DATA_RANGE,",")
			ELSE
				DATA_RANGEArray = Array("")
			End IF

			RW_FLAG = rs("RW_FLAG")
			IS_DEFAULT = rs("IS_DEFAULT")
			IF IS_DEFAULT&""="" Then
				IS_DEFAULT = "N"
			End IF
		ELSE
			response.write "<script>alert('目前沒有該筆資料!!');history.back();</script>"	
			response.end
		End IF
	rs.Close
ELSE
	act = "add"
	DATA_RANGEArray = Array("")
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
		<Form action="Members_Add_do.asp" method="post" name="theForm">
		<TR>
			<TD colspan="2" align="center" bgcolor="#FFFFCC" ><span class="pageName"><B><%IF act="add" Then%>新增<%ELSE%>修改<%END IF%> 帳號</B></span></TD>
		</TR>
		<TR>
			<TD width="84" align="right"><span class="FormTitle">登入ID*：</span></TD>
		  <TD width="576" align="left"><Input type="text" name="Login_Id" size="20" value="<%=Login_Id%>"></TD>
		</TR>
		<TR>
			<TD width="84" align="right"><span class="FormTitle">登入密碼*：</span></TD>
		  <TD width="576" align="left"><Input type="text" name="Login_PW" size="20" value="<%=Login_PW%>"></TD>
		</TR>
		<TR>
			<TD width="84" align="right"><span class="FormTitle">姓名*：</span></TD>
		  <TD width="576" align="left"><Input type="text" name="Full_Name" size="20" value="<%=Full_Name%>"></TD>
		</TR>  
        
		<TR>
			<TD width="84" align="right"><span class="FormTitle">登入群組：</span></TD>
		  <TD width="576" align="left"><SELECT name="Group_ID" class="FormText" style="width:120px;font-size:11px;">
          <Option></Option>
		<%
			call MakeCombo("SELECT Group_NM,Group_ID FROM Groups order by Sort_ID","Group_NM","Group_ID",Group_ID)
		%></SELECT> </TD>
		</TR>  
       
		<TR>
			<TD width="84" align="right"><span class="FormTitle">是否啟用：</span></TD>
		  <TD width="576" align="left"><SELECT class="FormText" name="ENABLED_FLAG">
          <%
		  call MakeCombo("SELECT DESCR,STATUS FROM STATUS_DESC WHERE STATUS_TYPE=1 ORDER BY SORT_ID","DESCR","STATUS",ENABLED_FLAG)
		  %>
		  </SELECT></TD>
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
