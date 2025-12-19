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
TableNM = "STATUS_DESC"
WHERESTR = "STATUS_TYPE in (SELECT STATUS_TYPE FROM STATUS_TITLE WHERE DISP_FLAG=1) "
UNIQIDFILED= "UNIQID"
ORDERSTR = "STATUS_TYPE,SORT_ID,STATUS "


'加入查詢條件
IF Request("STATUS_TYPE")<>"" Then
	QuerySTR = " AND STATUS_TYPE=" & Request("STATUS_TYPE")
End IF

WHERESTR = WHERESTR & QuerySTR

'response.write WHERESTR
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
SQLSTR = " SELECT * FROM "&TableNM&"  " & vbcrlf 
SQLSTR = SQLSTR & " WHERE "&UNIQIDFILED&" IN (  " & vbcrlf 
SQLSTR = SQLSTR & " 	select top "&(page*PageListSize)&" "&UNIQIDFILED&"  " & vbcrlf 
SQLSTR = SQLSTR & " 	from "&TableNM&" WHERE "&WHERESTR&" order by "&ORDERSTR  & vbcrlf 
SQLSTR = SQLSTR & "  ) " & vbcrlf 
IF page>1 then
SQLSTR = SQLSTR & " AND "&UNIQIDFILED&" NOT IN (  " & vbcrlf 
SQLSTR = SQLSTR & " 	select top "&(page-1)*PageListSize&" "&UNIQIDFILED&"  " & vbcrlf 
SQLSTR = SQLSTR & " 	from "&TableNM&" WHERE "&WHERESTR&" order by "&ORDERSTR  & vbcrlf 
SQLSTR = SQLSTR & "  )  " & vbcrlf 
END IF
SQLSTR = SQLSTR & " AND "&WHERESTR&"  " & vbcrlf 
SQLSTR = SQLSTR & " ORDER BY " & ORDERSTR  

ListSQL = SQLSTR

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
<br>

<table width="968" border="0" align="center" cellpadding="2" cellspacing="2">
		<Form action="index.asp" method="get">
		<TR>
			<TD height="25">
				<SELECT name="STATUS_TYPE" class="FormText">
				<Option value=""></Option>
				<%
				call MakeCombo("SELECT STATUS_TYPE,STATUS_TITLE FROM STATUS_TITLE WHERE DISP_FLAG=1 ORDER BY STATUS_TYPE","STATUS_TITLE","STATUS_TYPE",Request("STATUS_TYPE"))
				%>
				</Select>
				<Input type="submit" value="查詢" class="FormText">
			<Input type="hidden" name="p" value="Status_List">
			<Input type="hidden" name="subtab" value="<%=Request("Subtab")%>">
			</TD>
		</TR>
		</form>
</Table>


<%

set rs2 = Server.CreateObject("ADODB.RecordSet")
set rs3 = Server.CreateObject("ADODB.RecordSet")



		%>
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
  		<Form name="theForm" action="Status_Add_do.asp" method="post">
		<TR>
			<TD height="25" colspan="4">目前選項列表共有 <font class="Cool"><%=TotalCNT%></font>  筆。</TD>
			<TD colspan="2" align="right"><Input type="button" value="新增" onClick="window.location='index.asp?p=Status_Add&subtab=<%=Request("Subtab")%>';">
			<Input type="button" value="刪除" onClick="Form_Do('del');">
		  </TD>
		</TR>
		<TR class="tablehead">
			<TD height="25" width="10"></TD>
			<TD width="139">選項類別</TD>
			<TD width="135">選項代碼</TD>
			<TD width="180">選項文字</TD>
			<TD width="104" >排序編號</TD>
			<TD width="362">其它說明</TD>
		</TR>
		
		<%
		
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
		
		
		Do while NOT rs.eof and NOT icount > PageListSize - 1
			icount=icount+1
			IF icount mod 2 =1 Then
				bgcolor = "#FFFFFF"
			ELSE
				bgcolor = "#d7e2e2"
			End IF
			IF icount mod LineMax=0 Then
				response.write "<TR class=""tablebody"" bgcolor="""&bgcolor&""">" & vbcrlf
			End IF
			IF rs("Modify_Flag")>=1 Then
				Disp=" Disabled "
			ELSE	
				Disp=""
			End IF
		%>
			<TD width="8"><Input type="checkbox" name="UNIQID" value="<%=rs("UNIQID")%>" <%=Disp%>></TD>
			<TD align="center"><%=GetFieldValue("STATUS_TITLE","STATUS_TYPE="&rs("STATUS_TYPE"),"STATUS_TITLE")%></TD>
			<TD align="center"><%=rs("STATUS")%></TD>
			<TD align="left">
			<%IF rs("Modify_Flag")=1 Then%>
			<B><%=rs("DESCR")%></B>
			<%ELSE%>
			<A href="index.asp?p=Status_Add&subtab=3&UNIQID=<%=rs("UNIQID")%>"><%=rs("DESCR")%></a>
			<%END IF%>
			</TD>
			<TD align="center"><%=rs("SORT_ID")%></TD>
			<TD align="left"><%=rs("NOTES")%></TD>
		<%
			IF icount mod LineMax=0 Then
				response.write "</TR>" & vbcrlf
			End IF
			rs.MoveNext	
		loop
		%>
	<%
	ELSE
	End IF
rs.Close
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