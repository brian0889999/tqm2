<!--#include file="inc/Common.asp"-->
<!--#include file="inc/Func.asp"-->
<%
Response.Charset="BIG5"
page = request("page") '第幾頁
PageListSize=20 '每頁產品數量
LineMax = 1 '每行的產品數量
ShowPage = 10 '頁碼

if page = "" then page = 1 
IF Request("PageListSize")<>"" Then
	PageListSize = cint(Request("PageListSize"))
End IF


'設定SQL參數
TableNM = "GROUPS"
WHERESTR = "GROUP_ID > 0 "
ORDERSTR = "SORT_ID "

'取得總頁數
TotalCNT = GetFieldValue(TableNM,WHERESTR,"Count(*)")
TotalPages = (cint(TotalCNT)-(cint(TotalCNT) mod PageListSize))/PageListSize
IF cint(TotalCNT) mod PageListSize>0 Then
	TotalPages = TotalPages+1
End IF

'切換頁面的級距
IF TotalPages>100 Then
	PagesStep=10
ELSE
	PagesStep=1 
END IF



'利用SQL完成分頁
ListSQL =	"SELECT * FROM "&TableNM&" "& _
			"WHERE GROUP_ID IN ( "& _
						"select top "&(page*PageListSize)&" GROUP_ID " & _
						"from "&TableNM&" WHERE "&WHERESTR&" order by "&ORDERSTR& _
						" )"& _
			"AND GROUP_ID NOT IN ( "& _
						"select top "&(page-1)*PageListSize&" GROUP_ID "& _
						"from "&TableNM&" WHERE "&WHERESTR&" order by "&ORDERSTR& _
						" ) "& _
			"AND "&WHERESTR&" " & _
			"ORDER BY " & ORDERSTR	


SQLSTR = " SELECT * FROM "&TableNM&"  " & vbcrlf 
SQLSTR = SQLSTR & " WHERE GROUP_ID IN (  " & vbcrlf 
SQLSTR = SQLSTR & " 	select top "&(page*PageListSize)&" GROUP_ID  " & vbcrlf 
SQLSTR = SQLSTR & " 	from "&TableNM&" WHERE "&WHERESTR&" order by "&ORDERSTR  & vbcrlf 
SQLSTR = SQLSTR & "  ) " & vbcrlf 
IF page>1 then
SQLSTR = SQLSTR & " AND GROUP_ID NOT IN (  " & vbcrlf 
SQLSTR = SQLSTR & " 	select top "&(page-1)*PageListSize&" GROUP_ID  " & vbcrlf 
SQLSTR = SQLSTR & " 	from "&TableNM&" WHERE "&WHERESTR&" order by "&ORDERSTR  & vbcrlf 
SQLSTR = SQLSTR & "  )  " & vbcrlf 
END IF
SQLSTR = SQLSTR & " AND "&WHERESTR&"  " & vbcrlf 
SQLSTR = SQLSTR & " ORDER BY " & ORDERSTR  

ListSQL = SQLSTR

'response.write listsql
'response.end

%>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head>
<meta http-equiv="Content-Type" content="text/html; charset=big5" />
<title>案件派遣列表</title>
<style type="text/css">
<!--
@import url("style/DIS.css");
-->
</style>
</head>
<body>
<%

set rs2 = Server.CreateObject("ADODB.RecordSet")
set rs3 = Server.CreateObject("ADODB.RecordSet")


rs.Open ListSQL,Objconn,3,1
	IF rs.recordcount > 0 Then
		rs.MoveFirst
		
		If CInt(Page) < 1 Then Page = 1
		If CInt(Page) > Cint(TotalPages) Then Page = TotalPages
		'response.write TotalPages
		
		icount=0
		
		'取得網址列的參數並將page=清除,重新組合參數
		param = EarseIEurl(GetIEurl,"page")
		
		'下方show頁碼數字的範圍
		IF TotalPages > ShowPage Then
			IF cint(Page)-(showpage/2)<=0 Then
				Spage = 1
			ELSE
				Spage = cint(Page)-4
			End IF
			IF Spage+showpage>=TotalPages Then
				EPage = TotalPages
			ELSE
				EPage = Spage+9
			End IF
		ELSE
			Spage = 1
			Epage = TotalPages
		End IF

		%>

<br>
<script>
function Form_Do(actstr){
	var doflag = false;
	if(actstr=="del"){
		if(window.confirm("您確定要刪除，若要刪除請按下確定!!"))
		{
		doflag = true;
		}
	}
	else
	{
	doflag = true;
	}
	if(doflag){
	document.theForm.act.value=actstr;
	document.theForm.submit();
	}
}
</script>	


	
<table width="968" border="0" align="center" cellpadding="2" cellspacing="2">
		<TR>
			<TD height="25" colspan="4">目前 群組列表 共有 <font class="Cool"><%=TotalCNT%></font>  筆。</TD>
			<TD align="right"><Input type="button" value="新增" onClick="window.location='index.asp?p=Group_Add&act=add&subtab=<%=Session("Subtab")%>';return false;">
			<Input type="button" value="刪除" onClick="Form_Do('del');">
			</TD>
		</TR>
  		<Form name="theForm" action="Group_Add_do.asp" method="post">
		<TR class="tablehead">
			<TD height="25" width="8"></TD>
			<TD width="76">群組編號</TD>
		  <TD width="130">群組名稱</TD>
		  <TD width="108">群組身分</TD>
		  <TD width="614">權限列表</TD>
            
		</TR>
		
		<%Do while NOT rs.eof and NOT icount > PageListSize - 1
			icount=icount+1
			IF icount mod 2 =1 Then
				bgcolor = "#FFFFFF"
			ELSE
				bgcolor = "#d7e2e2"
			End IF
			IF icount mod LineMax=0 Then
				response.write "<TR class=""tablebody"" bgcolor="""&bgcolor&""">" & vbcrlf
			End IF
			DATA_RANGESHOW=""
			select case rs("Group_Auth")
				case "0"
					AUTH_DESC="一般使用者"			
				case "1"
					AUTH_DESC="管理人員"			
				case "2"
					AUTH_DESC="系統管理"				
			end select
			
			AUTH_SHOW = ""
			AUTHSELECT = "SELECT Page_Title FROM VW_PAGE_AUTH where PARENT_ID IS NOT NULL AND GROUP_ID=" & rs("GROUP_ID") & " ORDER BY PARENT_ID,SORT_ID "
			rs2.Open AUTHSELECT,Objconn,3,1
				IF rs2.recordcount > 0 Then
					rs2.MoveFirst
					Do while NOT rs2.eof
						IF AUTH_SHOW="" Then
							AUTH_SHOW = "<Div style='display:inline;width:100px;'>"&rs2(0)&"</div>"
						ELSE
							AUTH_SHOW = AUTH_SHOW & "<Div style='display:inline;width:100px;'>" & rs2(0) & "</div>"
						END IF
						rs2.MoveNext
					Loop
				End IF
			rs2.Close
			
			
			
				
		%>
			<TD width="8"><Input type="checkbox" name="GROUP_ID" value="<%=rs("GROUP_ID")%>"></TD>
			<TD align="center"><%=rs("GROUP_ID")%></TD>
			<TD align="center"><A href="index.asp?p=Group_Add&subtab=2&Group_ID=<%=rs("GROUP_ID")%>"><%=rs("GROUP_NM")%></a></TD>
			<TD align="left"><%=AUTH_DESC%></TD>
			<TD align="left"><%=AUTH_SHOW%></TD>
		<%
			IF icount mod LineMax=0 Then
				response.write "</TR>" & vbcrlf
			End IF
			rs.MoveNext	
		loop
		%>
		<Input type="hidden" value="del" name="act">
		</Form>
</Table>

<br>


<%
'當總頁數大於1時，才show頁碼。
'頁碼---START
IF TotalPages>1 Then%>
<table cellspacing="0" cellpadding="0" align="center" border="0">
  <tr>
    <td class="style1" valign="middle" align="center">
	<%
	
	IF cint(Page)>1 Then response.write "<a href="""&param&"&page="&cint(page)-1&""">上一頁</a> &nbsp;&nbsp;"
	For i=SPage to EPage
		IF i=cint(Page) Then
			response.write "<span style='color:#990000;font-weight:bold'>"&i&"</span> "
		ELSE
			response.write "<a href="""& param &"&page="&i&""">"&i& "</a> "
		End IF
	Next
	IF cint(Page)<TotalPages Then response.write " &nbsp;&nbsp;<a href="""&param&"&page="&cint(page)+1&""">下一頁</a>"
	%>	
	</td>
  </tr>
</table>
<%End IF
'頁碼---end
%>
		<%
	ELSE
	End IF
rs.Close
%>


</body>
</html>
<!--#include file="inc/Close_Connection.asp"-->
<Script>
function delCase(caseid){
	if(window.confirm("確定刪除?!"))
	{
		$.ajax({
			url: "inc/delCase.asp",
			dataType : "html",
			data: "uniqid="+caseid,
			type: "POST",
			error: function() { alert("error") },
			success: function(msg){
				window.location='<%=GetIEurl()%>';
			}
		});
	}
}



</Script>