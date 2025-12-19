<!--#include file="inc/Common.asp"-->
<!--#include file="inc/Func.asp"-->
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
TableNM="Members"


WHERESTR = "1=1 "
UNIQIDFILED= "UNIQID"
ORDERSTR = "Login_Id,Full_Name "


'加入查詢條件

IF Request("LoginId")&"">"" Then
	QuerySTR = QuerySTR & " AND Login_Id ='" & Request("LoginId") & "'"
End IF

IF Request("Full_Name")&"">"" Then
	QuerySTR = QuerySTR & " AND Full_Name like '%" & Request("Full_Name") & "%'"
End IF

IF Request("Group_ID")&"">"" Then
	QuerySTR = QuerySTR & " AND (Group_ID="&Request("Group_ID")&") " & vbcrlf
End IF

'response.end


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

'response.write ListSQL
'response.write Request("Group_ID")

%>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head>
<meta http-equiv="Content-Type" content="text/html; charset=big5" />
<title>人員資料維護</title>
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
      <td colspan="10" align="center" height="25"><b>請輸入查詢條件</b></td>
    </tr>
    <tr>
      <td width="107" align="right"><span class="FormTitle">群組：</span></td>
      <td width="182" ><SELECT name="Group_ID" class="FormText">
      <Option></Option>
		<%
		call MakeCombo("SELECT Group_NM,Group_ID FROM Groups order by Sort_ID","Group_NM","Group_ID",Request("Group_ID"))
		%></SELECT>
	  </td>
	  <td width="95" align="right"><span class="FormTitle">姓名：</span></td>
	  <td width="251"><Input type="text" name="Full_Name" size="20" value="<%=Request("Full_Name")%>" class="FormText"></td>
	  <td width="73" align="right"><span class="FormTitle">帳號：</span></td>
	  <td width="219"><Input type="text" name="LoginId" size="20" value="<%=Request("LoginId")%>" class="FormText"></td>
    </tr>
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
			
  		<Form name="theForm" action="Members_List_do.asp" method="post">
		<TR>
			<TD height="25" colspan="5">目前 登入帳號資料 共有 <font class="Cool"><%=TotalCNT%></font>  筆。</TD>
			<TD colspan="6" align="right">
            <Input type="button" value="新增" onClick="window.location='index.asp?p=Members_Add&subtab=<%=requesT("subtab")%>';"  class="FormText">
            <Input type="button" value="資料更新" onClick="Form_Do('edit');"  class="FormText">
            <Input type="button" value="刪除" onClick="Form_Do('del');"  class="FormText">
			<!--
            <Input type="button" value="匯出EXCEL" class="FormText" onclick="ExportExcel();">
            -->
		  </TD>
		</TR>
		<TR class="tablehead">
		  <TD height="25" width="20"></TD>
		  <TD width="100">姓名</TD>
		  <TD width="112">登入帳號</TD>
          <TD width="110">登入密碼</TD>
          <TD width="137">主要群組</TD>
          <TD width="87">帳號啟用</TD>
          <TD width="358" >&nbsp;</TD>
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
			<TD width="20"><Input type="hidden" name="UNIQID" value="<%=rs("UNIQID")%>">
            <Input type="hidden" name="IsCheck" value="0" id="IsCheckId<%=icount%>">
            <Input type="checkbox" onClick="docheck(this.checked,<%=icount%>);">
            </TD>
			<TD align="left"><Input type="text" name="Full_Name" value="<%=rs("Full_Name")%>" class="FormText" size="12"></TD>
            <TD align="left"><Input type="text" name="Login_ID" value="<%=rs("Login_ID")%>" class="FormText" size="12"></TD>
            <TD align="left"><Input type="text" name="Login_PW" value="<%=rs("Login_PW")%>" class="FormText" size="12"></TD>
            <TD align="left"><SELECT name="Group_ID" class="FormText" style="width:120px;font-size:11px;">
            <Option></Option>
			<%
			call MakeCombo("SELECT Group_NM,Group_ID FROM Groups order by Sort_ID","Group_NM","Group_ID",rs("Group_ID"))
			%></SELECT></TD>
            <TD align="center">
            <SELECT class="FormText" name="ENABLED_FLAG">
			<%
              call MakeCombo("SELECT DESCR,STATUS FROM STATUS_DESC WHERE STATUS_TYPE=1 ORDER BY SORT_ID","DESCR","STATUS",rs("ENABLED_FLAG"))
              %>
            </SELECT>
            </TD>
	        <TD >&nbsp;</TD>
            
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
</html>
<!--#include file="inc/Close_Connection.asp"-->
