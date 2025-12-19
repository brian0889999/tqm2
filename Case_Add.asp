<!--#include file="inc/Common.asp"-->
<!--#include file="inc/Func.asp"-->
<script src="js/jquery_custom.js" type="text/javascript"></script>
<link href="css/ui-lightness/jquery_ui.css" rel="stylesheet" type="text/css" />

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
	SQLSTR = "SELECT * FROM Case_Basic WHERE UNIQID=" & UNIQID
	rs.Open SQLSTR,Objconn,3,1
		IF rs.recordcount > 0 Then
			UNIQID = rs("UNIQID")
			BankCaseNo  = rs("BankCaseNo")
			CaseNo  = rs("CaseNo")
			UnitName  = rs("UnitName")
			CaseDate  = rs("CaseDate")
			CaseTime  = rs("CaseTime")
			UserName  = rs("UserName")
			UserID  = rs("UserID")
			Address  = rs("Address")
			UserAddress  = rs("UserAddress")
			Reason  = rs("Reason")
			Hospital  = rs("Hospital")
			BankPayLimitDate  = rs("BankPayLimitDate")
			readonlystr = " readonly "
		ELSE
			response.write "<script>alert('目前沒有該筆資料!!');history.back();</script>"	
			response.end
		End IF
	rs.Close
ELSE
	act = "add"
	CaseDate = dateformat(now,1)
End IF

set rs2 = Server.CreateObject("ADODB.RecordSet")
set rs3 = Server.CreateObject("ADODB.RecordSet")

Redim ArrETA(99)
Redim ArrETD(99)


%>
<Table width="100%" align="center" cellpadding="0" cellspacing="0">
<TR>
	<TD height="20"></TD>
</TR>
<TR>
	<TD>
	<Table align="center" width="780" cellpadding="2" cellspacing="2" border="1">	
		<Form action="Case_Add_do.asp" method="post" name="theForm">
		<TR>
			<TD colspan="2" align="center" bgcolor="#FFFFCC" ><span class="pageName"><B><%IF act="add" Then%>新增<%ELSE%>修改<%END IF%> 救護案件</B></span></TD>
		</TR>
		<TR>
		  <TD width="208" align="right"><span class="FormTitle">案件編號*：</span></TD>
		  <TD width="552" align="left"><Input type="text" name="BankCaseNo" value="<%=BankCaseNo%>" size="10" maxlength="5" class="FormText" <%=readonlystr%>><b>(唯一值，不可重複)</b>
          </TD>
		</TR>        
		<TR>
		  <TD align="right"><span class="FormTitle">救護編號*：</span></TD>
		  <TD align="left"><Input type="text" name="CaseNo" value="<%=CaseNo%>" size="20" class="FormText" <%=readonlystr%>><b>(唯一值，不可重複)</b>
          </TD>
		</TR>    
		<TR>
		  <TD align="right"><span class="FormTitle">出勤分隊：</span></TD>
		  <TD align="left"><Input type="text" name="UnitName" value="<%=UnitName%>" size="30" class="FormText">
          </TD>
		</TR>    
		<TR>
		  <TD align="right"><span class="FormTitle">使用日期及時間*：</span></TD>
		  <TD align="left"><Input type="text" name="CaseDate" value="<%=CaseDate%>" size="12" maxlength="10" class="FormText" id="DT1">(YYYY/MM/DD) <Input type="text" name="CaseTime" value="<%=CaseTime%>" size="12" maxlength="8" class="FormText"> (HH:MM:SS)
          </TD>
		</TR>    
		<TR>
		  <TD align="right"><span class="FormTitle">患者姓名*：</span></TD>
		  <TD align="left"><Input type="text" name="UserName" value="<%=UserName%>" size="30" class="FormText">
          </TD>
		</TR>  
        
		<TR>
		  <TD align="right"><span class="FormTitle">身份證字號*：</span></TD>
		  <TD align="left"><Input type="text" name="UserID" value="<%=UserID%>" size="30" class="FormText" maxlength="10">
          </TD>
		</TR>  
        
		<TR>
		  <TD align="right"><span class="FormTitle">使用地點*：</span></TD>
		  <TD align="left"><Input type="text" name="Address" value="<%=Address%>" size="70" class="FormText" >
          </TD>
		</TR>  
		<TR>
		  <TD align="right"><span class="FormTitle">患者地址：</span></TD>
		  <TD align="left"><Input type="text" name="UserAddress" value="<%=UserAddress%>" size="70" class="FormText">
          </TD>
		</TR>  
		<TR>
		  <TD align="right"><span class="FormTitle">使用事實：</span></TD>
		  <TD align="left"><Input type="text" name="Reason" value="<%=Reason%>" size="70" class="FormText">
          </TD>
		</TR>  
		<TR>
		  <TD align="right"><span class="FormTitle">送往醫院：</span></TD>
		  <TD align="left"><Input type="text" name="Hospital" value="<%=Hospital%>" size="30" class="FormText">
          </TD>
		</TR>  
		<TR>
		  <TD align="right"><span class="FormTitle">繳款截止日：</span></TD>
		  <TD align="left"><Input type="text" name="BankPayLimitDate" value="<%=BankPayLimitDate%>" size="12" class="FormText"  id="DT2" <%=readonlystr%>>(YYYY/MM/DD)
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

<script>	

function dodel(chkstatus,targetId){
	if(chkstatus){
		document.getElementById(targetId).value = "1";
	}else{
		document.getElementById(targetId).value = "0";		
	}
}




$(function() {

	$("#DT1").datepicker({
		setDate: "<%=CaseDate%>",
		dateFormat: "yy/mm/dd"
	});
	
	<%IF BankPayLimitDate&""="" Then%>
	$("#DT2").datepicker({
		setDate: "<%=BankPayLimitDate%>",
		dateFormat: "yy/mm/dd"
	});
	<%ENd IF%>
	
});
</script>




<!--#include file="inc/Close_Connection.asp"-->
