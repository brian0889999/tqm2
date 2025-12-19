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
	SQLSTR = "SELECT * FROM STATUS_DESC WHERE UNIQID=" & UNIQID
	rs.Open SQLSTR,Objconn,3,1
		IF rs.recordcount > 0 Then
			STATUS_TYPE = rs("STATUS_TYPE")
			STATUS_VALUE = rs("STATUS")
			DESCR = rs("DESCR")
			SORT_ID = rs("SORT_ID")
			NOTES = rs("NOTES")
			MODIFY_FLAG = rs("MODIFY_FLAG")
			IF MODIFY_FLAG&"">"" Then
				MODIFY_FLAG = cint(MODIFY_FLAG)
			ELSE
				MODIFY_FLAG = 0
			End IF
			IF MODIFY_FLAG>=1 Then
				READSTR = " READONLY "
				DISSTR = " DISABLED "
			End IF
		ELSE
			response.write "<script>alert('目前沒有該筆資料!!');history.back();</script>"	
			response.end
		End IF
	rs.Close
ELSE
	act = "add"
	SORT_ID=99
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
		<Form action="STATUS_Add_do.asp" method="post" name="theForm">
		<TR>
			<TD colspan="2" align="center" bgcolor="#FFFFCC" ><span class="pageName"><B><%IF act="add" Then%>新增<%ELSE%>修改<%END IF%> 選項說明</B></span></TD>
		</TR>
		<TR>
			<TD width="118" align="right"><span class="FormTitle">選項類別*：</span></TD>
		  <TD width="542" align="left">
		  <%IF DISSTR&"">"" Then%>
		  	<%=GetFieldValue("STATUS_TITLE","STATUS_TYPE="&STATUS_TYPE,"STATUS_TITLE")%><Input type="hidden" name="STATUS_TYPE" value="<%=STATUS_TYPE%>">
		  
		    <%ELSE%>
		  <SELECT name="STATUS_TYPE" class="FormText" <%=DISSTR%>>
				<%
				call MakeCombo("SELECT STATUS_TYPE,STATUS_TITLE FROM STATUS_TITLE WHERE DISP_FLAG=1 ORDER BY STATUS_TYPE","STATUS_TITLE","STATUS_TYPE",STATUS_TYPE)
				%>
		   </Select>		   
		   <%
		    END IF%>
		   </TD>
		</TR>
		<TR>
			<TD width="118" align="right"><span class="FormTitle">選項代碼*：</span></TD>
		  <TD width="542" align="left"><Input type="text" name="STATUS" size="5" value="<%=STATUS_Value%>" class="FormText" <%=READSTR%>></TD>
		</TR>
		<TR>
			<TD width="118" align="right"><span class="FormTitle">選項文字*：</span></TD>
		  <TD width="542" align="left"><Input type="text" name="DESCR" style="width:500px;" value="<%=DESCR%>" class="FormText"  <%=READSTR%>></TD>
		</TR>
		
		<TR>
			<TD width="118" align="right"><span class="FormTitle">排序編號：</span></TD>
		  <TD width="542" align="left"><Input type="text" name="SORT_ID" size="5" value="<%=SORT_ID%>" class="FormText"></TD>
		</TR>
		<TR>
			<TD width="118" align="right"><span class="FormTitle">其它說明：</span></TD>
		  <TD width="542" align="left"><textarea class="FormText" cols="70" rows="3" name="NOTES"><%=NOTES%></textarea></TD>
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
