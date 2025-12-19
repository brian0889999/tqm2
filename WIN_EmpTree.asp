<%Response.Charset="big5"%>
<!--#include file="inc/Common.asp"-->
<!--#include file="inc/Func.asp"-->
<%
EmpNo=Request("EmpNo")
YYYY = RequesT("YYYY")
empcnt = 0
%>
<style type="text/css">
<!--
.Default {
	font-family: "新細明體";
	FONT-WEIGHT: Normal;
	COLOR: #000000;
	FONT-SIZE: 12px;
	TEXT-DECORATION: none;
	LETTER-SPACING: 0px;
	LINE-HEIGHT: 18px 
}
.Title_Blue {
	font-family: "新細明體";
	COLOR: #002F80; 
	FONT-SIZE: 12px; 
	FONT-WEIGHT: Bold; 
	TEXT-DECORATION: none; 
	LETTER-SPACING: 0px; 
	LINE-HEIGHT: 18px 
}
.Title {
	font-family: "新細明體";
	COLOR: #000000; 
	FONT-SIZE: 12px; 
	FONT-WEIGHT: Bold; 
	TEXT-DECORATION: none; 
	LETTER-SPACING: 0px; 
	LINE-HEIGHT: 18px 
}

.Cool {
	font-family: "新細明體";
	COLOR: #C20000; 
	FONT-SIZE: 12px; 
	FONT-WEIGHT: Bold; 
	TEXT-DECORATION: none; 
	LETTER-SPACING: 0px; 
	LINE-HEIGHT: 18px 
}

.style1 {
	font-family: "標楷體";
	font-size: 24px;
	LINE-HEIGHT: 30px
	}

.style2 {
	font-family: "新細明體";
	font-size: 12px;
	LINE-HEIGHT: 20px
	}


-->
</style>
<script src="js/jquery.js"></script>
<body leftmargin="0" topmargin="0" class="Default" onLoad="clearloading();">
<form action="WIN_EmpTree.asp" method="get" name="thisForm">
<Input type="hidden" name="YYYY" value="<%=YYYY%>">
請選擇主管員編：<Input type="text" name="EmpNo" class="Default" maxlength="10" size="6" value="<%=Request("EmpNo")%>" onFocus="this.select();">&nbsp;<Input type="submit" value="查詢" class="Default">
</form>
<%IF RequesT("EmpNo")&"">"" Then%>
<Font class="style1"><%=Request("Titles")%></Font>
<%
Set rs = Server.CreateObject("ADODB.RecordSet")
%>
<div id="loadDiv"><Img src="Images/loading.gif"></div>
<%
response.Flush()

EmpSTR="SELECT A.empno,A.empnm,A.comno,B.comnm,A.workno,C.worknm,A.tilno,D.tilnm,A.wdat,C.tdate " & _
		"FROM NS2F_1.wBOGA_SQL.dbo.Empmsf as A,NS2F_1.wBOGA_SQL.dbo.Company as B,NS2F_1.wBOGA_SQL.dbo.Worksite as C,NS2F_1.wBOGA_SQL.dbo.Tilmsf as D " & _
		"WHERE A.comno = B.comno AND A.workno = C.workno AND A.tilno = D.tilno AND A.empno='"&EmpNo&"' " & _
		"and isnull(A.odat,'')='' "
'response.write EmpSTR		
rs.Open EmpSTR,OBJconn,3,1
	IF NOT rs.eof Then
	
Dim empcnt

empcnt = 0

%>
<div>
<Input type="button" onClick="fnselectallon();" value="全選">
<Input type="button" onClick="fnselectalloff();" value="全不選">
<Input type="button" onClick="formsubmit();" value="勾選完畢">
</div>
<dir>
	<form action="WIN_EmpTree_Do.asp" method="post" name="theForm">
    <Input type="hidden" name="BossEmpNo" value="<%=trim(rs("empno"))%>" id="BossEmpNo">
    <Input type="hidden" name="BossEmpNM" value="<%=trim(rs("empnm"))%>" id="BossEmpNm">
	<Input type="hidden" name="YYYY" value="<%=YYYY%>">
	<li>
<%
		IF not IsDate(trim(rs(9))) Then
			fontclass="Title"
		ELSE
			fontclass="Title_Blue"
		End IF
		IF instr(trim(rs(5)),"專職維修")>0 Then
			fontclass="Cool"
		End IF
		'response.write "<A href='ASP_P_C_TREE.asp?EMPID="&trim(rs(0))&"'><Font class=""Title"">" & trim(rs(1)) & "</Font></a> <Font class=""Title_Blue"">" & trim(rs(7)) & "</font>"
		response.write "<Font class=""Title"">" & trim(rs(1)) & " " & trim(rs(7)) & " ( <Font class="""&fontclass&""">" & trim(rs(5)) & "</font> )</Font>"
		extendTree(trim(rs(0)))
%>
	</li>
    </form>
</dir>
<div>
<Input type="button" onClick="fnselectallon();" value="全選">
<Input type="button" onClick="fnselectalloff();" value="全不選">
<Input type="button" onClick="formsubmit();" value="勾選完畢">
</div>

<%

	ELSE
		response.write "<Font class=""Cool"">無此主管資料!!</font>"	
	End IF
rs.Close
END IF


Function extendTree(EmpID)
	Set FuncDBASE = Server.CreateObject("ADODB.Connection")
	FuncDBASE.Open DBConnSTR
	Set Func_rs = Server.CreateObject("ADODB.RecordSet")
	IF EmpID<>"" Then
		FuncEmpSTR="SELECT A.empno,A.empnm,A.comno,B.comnm,A.workno,C.worknm,A.tilno,D.tilnm,A.wdat,C.tdate " & _
		"FROM NS2F_1.wBOGA_SQL.dbo.Empmsf as A,NS2F_1.wBOGA_SQL.dbo.Company as B,NS2F_1.wBOGA_SQL.dbo.Worksite as C,NS2F_1.wBOGA_SQL.dbo.Tilmsf as D " & _
		"WHERE A.comno = B.comno AND A.workno = C.workno AND A.tilno = D.tilno AND A.directno='"&EmpID&"' " & _
		"AND isnull(A.odat,'')='' " & _
		"ORDER BY A.workno,A.tilno DESC,A.wdat"
		Func_rs.Open FuncEmpSTR,FuncDBASE,3,1
			IF NOT Func_rs.eof Then
				response.write "<dir>" & vbcrlf
				while NOT Func_rs.eof
					empcnt = empcnt + 1
					IF not IsDate(trim(Func_rs(9))) Then
						fontclass="Title"
					ELSE
						fontclass="Title_Blue"
					End IF
					IF instr(trim(Func_rs(5)),"專職維修")>0 Then
						fontclass="Cool"
					End IF
					'response.write "<li>"& vbcrlf & "<A href='ASP_P_C_TREE.asp?EMPID="&trim(Func_rs(0))&"'><Font class=""Title"">" & trim(Func_rs(1)) & "</Font></a> <Font class=""Title_Blue"">" & trim(Func_rs(7)) & "</font>" & vbcrlf
					response.write "<li>"& vbcrlf & "<Font class=""Title""><Input type=""checkbox"" name=""EmpNoChk"" id=""chkid"&empcnt&""" value="""&trim(Func_rs(0))&""" checked>" & trim(Func_rs(1)) & " "&trim(Func_rs(7))&" ( <Font class="""&fontclass&""">" & trim(Func_rs(5)) & "</font> )</Font>" & vbcrlf 
					extendTree(trim(Func_rs(0)))
					response.write "</li>" & vbcrlf
					Func_rs.MoveNext
				wend
				response.write "</dir>" & vbcrlf
			End IF
		Func_rs.Close
	END IF
End Function

%>
<br><br>
</Body>
<Script>
function clearloading(){
	$("#loadDiv").html("");
}


function fnselectallon(){
	for(i=0;i<<%=empcnt%>;i++){
		document.getElementById("chkid"+(i+1)).checked = true;
	}	
}

function fnselectalloff(){
	for(i=0;i<<%=empcnt%>;i++){
		document.getElementById("chkid"+(i+1)).checked = false;
	}	
}

function formsubmit(){
	if(beforeSubmit()){
	document.theForm.submit();
	}
}

function beforeSubmit(){
	opener.document.getElementById("BossNo").value=document.getElementById("BossEmpNo").value;
	opener.document.getElementById("BossNm").value=document.getElementById("BossEmpNm").value;
	opener.clearDiv();
	return true;
}

</Script>
<!--#include file="inc/Close_Connection.asp"-->
