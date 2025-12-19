<!--#include file="inc/Common.asp"-->
<!--#include file="inc/Func.asp"-->
<style type="text/css">
<!--
@import url("style/DIS.css");
-->
</style>

<%
Response.Charset="BIG5"

If request("act")<>"add" Then
	GROUP_ID=Request("Group_ID")
	act="edit"
	SQLSTR = "SELECT * FROM GROUPS WHERE GROUP_ID=" & GROUP_ID
	rs.Open SQLSTR,Objconn,3,1
		IF rs.recordcount > 0 Then
			ENABLE_FLAG=rs("ENABLE_FLAG")
			IF ENABLE_FLAG=1 Then
				ENABLE = " checked "
			ELSE
				ENABLE1 = " checked "
			END IF
			Group_Auth = cdbl(rs("Group_Auth"))
			Group_NM = rs("Group_NM")
			SORT_ID = rs("SORT_ID")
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
		<Form action="Group_Add_do.asp" method="post" name="theForm">
		<TR>
			<TD colspan="2" align="center" bgcolor="#FFFFCC" ><span class="pageName"><B><%IF act="add" Then%>新增<%ELSE%>修改<%END IF%> 群組</B></span></TD>
		</TR>
		<TR>
			<TD width="84" align="right"><span class="FormTitle">群組名稱*：</span></TD>
		  <TD width="576" align="left"><Input type="text" name="Group_NM" size="20" value="<%=GROUP_NM%>"></TD>
		</TR>
		<TR>
			<TD width="84" align="right"><span class="FormTitle">群組身分：</span></TD>
		  <TD width="576" align="left"><Select name="Group_Auth">
			<Option value="0">一般</Option>
            <Option value="1" <%IF Group_Auth=1 Then response.write "selected"%>>管理人員</Option>
			<Option value="2" <%IF Group_Auth=2 Then response.write "selected"%>>系統管理</Option>
		  </Select>
		  </TD>
		</TR>

		<TR>
			<TD width="84" align="right"><span class="FormTitle">排序編號：</span></TD>
		  <TD width="576" align="left"><Input type="text" name="SROT_ID" size="5" value="<%=SORT_ID%>"></TD>
		</TR>
		<TR>
			<TD align="right"><span class="FormTitle">權限設定：</span></TD>
			<TD>
			
<Table width="100%" cellpadding="2" cellspacing="2" border="1" >
					<TR bgcolor="#FFFF99">
						<TD width="100" align="center" height="25">主選單</TD>
						<TD width="150" align="center">功能名稱</TD>
						<TD align="center">使用權限</TD>
					</TR>
					<%
					PageList = "SELECT * FROM PAGES WHERE PARENT_ID IS NULL AND PAGE_TYPE in (0,2) ORDER BY SORT_ID "
					rs.open PageList,Objconn,3,1
						IF rs.recordcount > 0 Then
							rs.MoveFirst
							icnt=0
							Do while not rs.eof
								icnt = icnt +1
								
								pvalue = 0
								IF act="edit" Then
									pchk0=""
									pchk1=""

									PAGE_AUTH = GetFieldValue("GROUPS_AUTH","PAGE_ID="&rs("PAGE_ID")&" AND GROUP_ID="&GROUP_ID,"PAGE_AUTH")
									SELECT CASE PAGE_AUTH&""
										CASE "1"
											pchk1 = " checked "
											pvalue = 1
										CASE ELSE 
											pchk0 = " checked "
											pvalue = 0
									END SELECT
								ELSE
									pchk0 = " checked "
									pvalue = 0
								End IF
								
								
								%>
								<TR bgcolor="#CCCCCC">
									
									<TD height="25" align="center"><%=rs("Page_TITLE")%></TD>
									<TD>&nbsp;</TD>
									<TD>
									<Input name="PAGE_ID" type="hidden" value="<%=rs("PAGE_ID")%>">
									<Input name="PAGE_AUTH" type="hidden" value="<%=pvalue%>">
									<Input type="radio" value="0" name="cnk<%=icnt%>" onclick="document.theForm.PAGE_AUTH[<%=icnt-1%>].value=this.value;" <%=pchk0%>>&nbsp; 不開放
									<Input type="radio" value="1" name="cnk<%=icnt%>" onclick="document.theForm.PAGE_AUTH[<%=icnt-1%>].value=this.value;" <%=pchk1%>>&nbsp; 開放
									</TD>
								</TR>
								<%
								
								ChileParent = "SELECT * FROM PAGES WHERE PARENT_ID=" & rs("PAGE_ID") & " AND PAGE_TYPE in (0,2) ORDER BY SORT_ID "
								rs2.Open ChileParent,Objconn,3,1
									IF rs2.recordcount >0 Then
										rs2.MOveFirst
										Do while NOT rs2.eof
											icnt = icnt+1
											
											pvalue=0			
											IF act="edit" Then
												pchk0=""
												pchk1=""
			
												PAGE_AUTH = GetFieldValue("GROUPS_AUTH","PAGE_ID="&rs2("PAGE_ID")&" AND GROUP_ID="&GROUP_ID,"PAGE_AUTH")
												SELECT CASE PAGE_AUTH&""
													CASE "1"
														pchk1 = " checked "
														pvalue = 1
													CASE ELSE 
														pchk0 = " checked "
														pvalue = 0
												END SELECT
											End IF											
										%>
										<TR>
											
											<TD height="25">&nbsp;</TD>
											<TD align="center"><%=rs2("Page_TITLE")%></TD>
											<TD>
											<Input name="PAGE_ID" type="hidden" value="<%=rs2("PAGE_ID")%>">
											<Input name="PAGE_AUTH" type="hidden" value="<%=pvalue%>">
											<Input type="radio" value="0" name="cnk<%=icnt%>" onclick="document.theForm.PAGE_AUTH[<%=icnt-1%>].value=this.value;" <%=pchk0%>>&nbsp; 不開放
									<Input type="radio" value="1" name="cnk<%=icnt%>" onclick="document.theForm.PAGE_AUTH[<%=icnt-1%>].value=this.value;" <%=pchk1%>>&nbsp; 開放
											</TD>
										</TR>
										<%
											rs2.MoveNext
										Loop
									End IF
								rs2.Close
								
								
								rs.MoveNext
							Loop
						End IF
					rs.Close
					%>
				</Table>
			</TD>
		</TR>
		<TR>
			<TD colspan="2" align="center">
				<Input type="hidden" name="GROUP_ID" value="<%=GROUP_ID%>">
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
