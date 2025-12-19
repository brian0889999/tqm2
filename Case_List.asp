<!--#include file="inc/Common.asp"-->
<!--#include file="inc/Func.asp"-->
<script src="js/jquery_custom.js" type="text/javascript"></script>
<link href="css/ui-lightness/jquery_ui.css" rel="stylesheet" type="text/css" />

<%
Response.Charset="BIG5"
page = request("page") '第幾頁
PageListSize=50 '每頁產品數量
LineMax = 1 '每行的產品數量
ShowPage = 10 '頁碼

if page = "" then page = 1 
IF Request("PageListSize")<>"" Then
	PageListSize = cint(Request("PageListSize"))
End IF




'設定SQL參數
TableNM=" Case_Basic " & vbcrlf 

WHERESTR = "UNIQID>0 "
UNIQIDFILED= "UNIQID"
ORDERSTR = "BankCaseNo desc "


'加入查詢條件
IF RequesT("CaseNo")&"">"" Then
	QuerySTR = QuerySTR & " and CaseNo = '"&request("CaseNo")&"' "	
end if

IF RequesT("BankCaseNo")&"">"" Then
	QuerySTR = QuerySTR & " and BankCaseNo = '"&request("BankCaseNo")&"' "	
end if



IF Request("DT1")&"">"" Then
	IF IsDate(Request("DT1")) Then
		QuerySTR = QuerySTR & " and CaseDate >= "&FnSQL(request("DT1"),2)&" "
	end if
end if
IF Request("DT2")&"">"" Then
	IF IsDate(Request("DT2")) Then
		QuerySTR = QuerySTR & " and CaseDate <= "&FnSQL(request("DT2"),2)&" "
	end if
end if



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


'response.write listsql
'response.end

%>
<head>
<meta http-equiv="Content-Type" content="text/html; charset=big5" />
<title>通報案件列表</title>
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
      <td colspan="10" align="center" height="25"><b>【案件查詢】 請輸入查詢條件</b></td>
    </tr>
    <tr>
      <td width="158" align="right"><span class="FormTitle">案件編號：</span></td>
      <td width="312" ><Input type="text" name="BankCaseNo" size="20" value="<%=Request("BankCaseNo")%>" class="FormText"></td>
	  <td width="91" align="right"><span class="FormTitle">報案日期：</span></td>
	  <td width="376" colspan="3"><Input type="text" name="DT1" size="12" value="<%=Request("DT1")%>" class="FormText" id="DT1"> ~ <Input type="text" name="DT2" size="12" value="<%=Request("DT2")%>" class="FormText" id="DT2">(格式：YYYY/MM/DD)</td>
    </tr>
    <tr>
      <td align="right"><span class="FormTitle">救護編號：</span></td>
      <td ><Input type="text" name="CaseNo" size="20" value="<%=Request("CaseNo")%>" class="FormText"></td>
	  <td colspan="2">&nbsp;</td>
    </tr>
    
<script>
$(function() {

	$("#DT1").datepicker({
		setDate: "<%=Request("DT1")%>",
		dateFormat: "yy/mm/dd"
	});
	$("#DT2").datepicker({
		setDate: "<%=Request("DT2")%>",
		dateFormat: "yy/mm/dd"
	});

	
});	
	
</script>    
    
    <tr >
      <td colspan="10" align="center"><input name="submit" type="submit" value="查詢" /></td>
	</tr>
    <input type="hidden" name="search" value="1" />
  </form>
</table>


			</TD>
		</TR>
</Table>


<table width="968" border="0" align="center" cellpadding="2" cellspacing="2">
			
  		<Form name="theForm" action="Case_List_do.asp" method="post">
		<TR>
			<TD height="25" colspan="5">目前 您查詢的 案件資料 共有 <font class="Cool"><%=TotalCNT%></font>  筆。</TD>
			<TD colspan="6" align="right">
            <Input type="button" value="匯入" onClick="window.location='index.asp?p=Case_History_Import&subtab=<%=requesT("subtab")%>';"  class="FormText">
            <Input type="button" value="新增" onClick="window.location='index.asp?p=Case_Add&subtab=<%=requesT("subtab")%>';"  class="FormText">
            <Input type="button" value="刪除" onClick="Form_Do('del');"  class="FormText">
			<!--
            <Input type="button" value="匯出EXCEL" class="FormText" onclick="ExportExcel();">
            -->
		  </TD>
		</TR>
		<TR class="tablehead">
		  <TD height="25" width="27"></TD>
		  <TD width="55">案件編號</TD>
          <TD width="120">救護編號</TD>
          <TD width="95">出勤分隊</TD>
          <TD width="140">使用日期時間</TD>
          <TD width="70">姓名</TD>
          <TD width="100">身分證號碼</TD>
          <TD width="220">地點</TD>
          <TD width="65">繳費期限</TD>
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

function docheck(dostatus,icnt){
	if(dostatus){
		document.getElementById("IsCheckId"+icnt).value=1;
	}else{
		document.getElementById("IsCheckId"+icnt).value=0;		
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
			IF icount mod LineMax=0 or icount = 1 Then
				%>
                <TR class="tablebody" bgcolor="<%=bgcolor%>">
                <%
			End IF
			
		%>
			<TD width="27"><Input type="hidden" name="UNIQID" value="<%=rs("UNIQID")%>">
            <Input type="hidden" name="IsCheck" value="0" id="IsCheckId<%=icount%>">
            <Input type="checkbox" onClick="docheck(this.checked,<%=icount%>);">
            </TD>
			<TD align="center"><A href="Case_Print.asp?BankCaseNo=<%=rs("BankCaseNo")%>" target="_blank"><%=rs("BankCaseNo")%></a></TD>
            <TD align="center"><A href="index.asp?p=Case_Add&Uniqid=<%=rs("UNIQID")%>"><%=rs("CaseNo")%></a></TD>
            <TD align="center"><%=rs("UnitName")%></TD>
            <TD align="center"><%=DateFormat(rs("CaseDate"),1)%>&nbsp;<%=rs("CaseTime")%></TD>
            <TD align="center"><%=rs("UserName")%></TD>
            <TD align="center"><%=rs("UserID")%></TD>
            <TD align="left"><%=rs("Address")%></TD>
            <TD align="center"><%=rs("BankPayLimitDate")%></TD>
		<%
			IF icount mod LineMax=0 or icount=rs.recordcount Then
				%>
                </TR>
				<%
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
</script>


<Script>
function EditGo(uniqid){
	document.listform.UNIQID.value=uniqid;
	document.listform.submit();
}
</Script>


<Form action="index.asp" method="post" name="listform">
<Input Name="p" type="hidden" value="Yarn_Add" >
<Input Name="subtab" type="hidden" value="<%=Session("subtab")%>" >
<Input Name="UNIQID" type="hidden" >
<Input type="hidden" name="SearchKey" value="<%=CombSearchKey()%>">
</Form>


</body>
<!--#include file="inc/Close_Connection.asp"-->
