<!--#include file="inc/Common.asp"-->
<!--#include file="inc/Func.asp"-->
<%
'On Error Resume Next
Response.Charset="BIG5"
page = request("page") '第幾頁
PageListSize=15 '每頁產品數量
LineMax = 1 '每行的產品數量
ShowPage = 10 '頁碼

if page = "" then page = 1 
IF Request("PageListSize")<>"" Then
	PageListSize = cint(Request("PageListSize"))
End IF


CustID = Request("CustID")
CustNM = Request("CustNM")

QuerySTR = ""

IF CustID&"">"" Then
	QuerySTR = QuerySTR & " AND CustID='"&CustID&"' "
end IF

IF CustNM&"">"" Then
	QuerySTR = QuerySTR & " AND CustNM like '%"&CustNM&"%' "
end IF


'設定SQL參數
TableNM="CUSTOMER"

WHERESTR = " 1=1 "
UNIQIDFILED= "UNIQID"
ORDERSTR = "CUSTID "


'加入查詢條件


WHERESTR = WHERESTR & QuerySTR

'response.write WHERESTR
'response.end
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
<title>客戶資料維護</title>
<style type="text/css">
<!--
@import url("style/DIS.css");
-->
</style>
</head>
<body>
<br>
<table width="968" border="0" align="center" cellpadding="2" cellspacing="2">
		<TR>
			<TD height="25">

<table align="center" width="100%" cellpadding="1" cellspacing="1" border="1" class="bodyText">
  <form name="SearchForm" method="get" action="index.asp">
    <input type="hidden" name="p" value="<%=Request("p")%>" />
    <input type="hidden" name="subtab" value="<%=Request("subtab")%>" />
    <tr bgcolor="#CCFFFF">
      <td colspan="8" align="center" height="25"><b>【客戶管理】 請輸入查詢條件</b></td>
    </tr>
    <tr>
      <td width="15%" align="right"><span class="FormTitle">客戶編號：</span></td>
      <td width="35%" ><Input type="text" name="CustID" size="15" value="<%=CustID%>" class="FormText"></td>
      <td width="15%" align="right"><span class="FormTitle">客戶名稱：</span></td>
      <td width="35%" ><Input type="text" name="CustNM" size="15" value="<%=CustNM%>" class="FormText"></td>     
    </tr>
    <tr >
      <td colspan="8" align="center"><input name="submit" type="submit" value="查詢" /></td>
	</tr>

    <input type="hidden" name="search" value="1" />
  </form>
</table>


			</TD>
		</TR>
</Table>


<table width="968" border="0" align="center" cellpadding="2" cellspacing="2">
			
		<Form action="Company_Export.asp" target="_blank" method="post" name="ExcelFrom">
			<Input type="hidden" name="is_active" value="<%=Request("is_active")%>">
			<Input type="hidden" name="parent_company_id" value="<%=Request("parent_company_id")%>">
			<Input type="hidden" name="company_nm" value="<%=Request("company_nm")%>">
			<Input type="hidden" name="COMPANY_ID" value="<%=Request("COMPANY_ID")%>">
			<Input type="hidden" name="actgr_id" value="<%=Request("actgr_id")%>">
		</Form>
  		<Form name="theForm" action="Customer_Add_do.asp" method="post">
		<TR>
			<TD height="25" colspan="3">目前 客戶資料 共有 <font class="Cool"><%=TotalCNT%></font>  筆。</TD>
			<TD colspan="6" align="right"><Input type="button" value="新增" onClick="window.location='index.asp?p=Customer_Add&subtab=<%=request("subtab")%>';"  class="FormText">
			<Input type="button" value="刪除"  class="FormText" onClick="Form_Do('del');">
			<!--
            <Input type="button" value="匯出EXCEL" class="FormText" onclick="ExportExcel();">
            -->
		  </TD>
		</TR>
		<TR class="tablehead">
		  <TD height="25" width="15"></TD>
		  <TD width="162">客戶編號</TD>
          <TD width="175">客戶名稱</TD>
          <TD width="157">登入ID</TD>
          <TD width="211">登入PW</TD>
          <TD width="210">最後修改日期</TD>
		</TR>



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
		
		%>
			<TD width="8"><Input type="checkbox" name="UNIQID" value="<%=rs("UNIQID")%>"></TD>
            <TD align="left"><A href="#" onClick="EditGo(<%=rs("UNIQID")%>);"><%=rs("CustID")%></a></TD>
            <TD align="left"><%=rs("CustNM")%></TD>
			<TD align="left"><%=rs("LoginID")%></TD>
			<TD align="left"><%=rs("LoginPW")%></TD>
            <TD align="center"><%IF rs("UPDATE_DT")&""="" then%><%=rs("CREATE_DT")%><%else%><%=rs("UPDATE_DT")%><%end if%></TD>
		<%
			IF icount mod LineMax=0 or icount=rs.recordcount Then
				response.write "</TR>" & vbcrlf
			End IF
			rs.MoveNext	
		loop

	ELSE
	End IF
rs.Close
%>
		<Input type="hidden" value="del" name="act">
		<Input type="hidden" name="subtab" value="<%=Request("subtab")%>">
        <Input type="hidden" name="SearchKey" value="<%=CombSearchKey()%>">		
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
	IF cint(Page)>(ShowPage/2) Then response.write "<a href="""&param&"&page=1"">第一頁</a> &nbsp;&nbsp;"
	IF cint(Page)>1 Then response.write "<a href="""&param&"&page="&cint(page)-1&""">上頁</a> &nbsp;&nbsp;"
	For i=SPage to EPage
		IF i=cint(Page) Then
			response.write "<span style='color:#990000;font-weight:bold'>"&i&"</span> "
		ELSE
			response.write "<a href="""& param &"&page="&i&""">"&i& "</a> "
		End IF
	Next
	IF cint(Page)<TotalPages Then response.write " &nbsp;&nbsp;<a href="""&param&"&page="&cint(page)+1&""">下頁</a>"
	IF cint(Page)<(TotalPages -(ShowPage/2)) Then response.write "&nbsp;&nbsp;<a href="""&param&"&page="&TotalPages&""">最末頁</a>"	
	%>	
	</td>
  </tr>
</table>
<%End IF
'頁碼---end
%>





<Script>
function DoGetCust(){
	OpenWinXYnew('WIN_FunCust.asp?FormNM=SearchForm&TextNM=Parent_Company_NM&ValueNM=Parent_Company_ID&cust=1&auth=1','','','scrollbars=yes,width=500,height=300',-200,0);
}

function GetItemList(company_id){
	OpenWinXYnew('WIN_Item_Inst.asp?company_id='+escape(company_id),'','','scrollbars=yes,resizable=yes,width=500,height=300',-500,0);
}


function ExportExcel(){
	document.ExcelFrom.submit();
}

function DoGetActgr(){
	OpenWinXYnew('WIN_FunActgr.asp?FormNM=SearchForm&TextNM=Actgr_NM&ValueNM=Actgr_ID&auth=1','','','scrollbars=yes,width=500,height=300',-200,0);
}

function EditGo(uniqid){
	document.listform.UNIQID.value=uniqid;
	document.listform.submit();
}


</Script>


<Form action="index.asp" method="post" name="listform">
<Input Name="p" type="hidden" value="Customer_Add" >
<Input Name="UNIQID" type="hidden" >
<Input type="hidden" name="SearchKey" value="<%=CombSearchKey()%>">
</Form>


</body>
</html>
<!--#include file="inc/Close_Connection.asp"-->
