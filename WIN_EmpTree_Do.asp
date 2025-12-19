<!--#include file="inc/Common.asp"-->
<!--#include file="inc/Func.asp"-->
<div><Img src="Images/loading.gif"></div>
<%response.Flush()%>
<%
EmpNoArray = FunSplit(Request("EmpNoChk"),",")
BossEmpNo = Request("BossEmpNo")
YYYY = Request("YYYY")
'response.write replace(Request("CheckItem"),",","<br>")
'response.end


for i=0 to Ubound(EmpNoArray)

	EmpNo = trim(EmpNoArray(i))
	
	SQLSTR = " select a.* " & vbcrlf 
	SQLSTR = SQLSTR & " ,tilnm =  (select tilnm from NS2F_1.wBOGA_SQL.dbo.Tilmsf where tilno=a.tilno )  " & vbcrlf 
	SQLSTR = SQLSTR & " ,payment = (select payment from vw_HRSalary where fyear="&YYYY&" and tilno=a.tilno and class1=a.class1 and class2=a.class2) " & vbcrlf 
	SQLSTR = SQLSTR & " from vw_HRMembers a " & vbcrlf 
	SQLSTR = SQLSTR & " where empno='"&EmpNo&"'  " & vbcrlf 
	'response.write sqlstr
	rs.open sqlstr,Objconn,3,1
		IF rs.recordcount > 0 Then
	%>	
	<div id="div<%=i%>" style="display:none;">    
	
		<div>
			  <div class="detailDiv" style="width:20px;">
                <Input type="checkbox" onclick="docheck(this.checked,'detactIdfuncnt');" checked="checked" id="chkboxIdfuncnt">
			  </div>
			  <Div class="detailDiv" style="width:80px;"><Input type="text" name="fundnm" style="width:80px;" class="FormText" id="Fundnmfuncnt" readonly value="<%=trim(rs("fundnm"))%>"></Div>
			  <Div class="detailDiv" style="width:70px;"><Input type="text" name="empno" style="width:70px;" class="FormText" id="Emonofuncnt" readonly value="<%=trim(rs("empno"))%>"></Div>
              <Div class="detailDiv" style="width:70px;"><Input type="text" name="empnm" style="width:70px;" class="FormText" id="Emonmfuncnt" readonly value="<%=trim(rs("empnm"))%>"></Div>
              <Div class="detailDiv" style="width:70px;"><Input type="text" name="tilnm" style="width:70px;" class="FormText" id="Tilnmfuncnt" readonly value="<%=trim(rs("tilnm"))%>"></Div>
              <Div class="detailDiv" style="width:40px;"><Input type="text" name="class1" style="width:40px;" class="FormText" readonly value="<%=rs("class1")%>"></Div>
              <Div class="detailDiv" style="width:40px;"><Input type="text" name="class2" style="width:40px;" class="FormText" readonly value="<%=rs("class2")%>"></Div>
              <Div class="detailDiv" style="width:80px;"><Input type="text" name="wdat" style="width:80px;" class="FormText" readonly value="<%=rs("wdat")%>"></Div>
              <Div class="detailDiv" style="width:80px;"><Input type="text" name="salary" style="width:80px;" class="FormText" readonly value="<%=rs("payment")%>"></Div>
               <Input type="hidden" name="comno" id="Comnofuncnt" value="<%=trim(rs("comno"))%>">
               <Input type="hidden" name="comnm" id="Comnmfuncnt" value="<%=trim(rs("comnm"))%>">
               <Input type="hidden" name="fundno" id="Fundnofuncnt" value="<%=trim(rs("accfund"))%>">
               <Input type="hidden" name="tilno" id="Tilnofuncnt" value="<%=trim(rs("tilno"))%>">
               <Input type="hidden" name="detact" value="add" id="detactIdfuncnt"> 
               <Input type="hidden" name="detUniq" value="0" >
		
		</Div>
	</Div>
	<script>
	//var thisdivhtml = $("#div<%=i%>").html();
	//opener.addrowWin(thisdivhtml);
	setTimeout("backrow(<%=i%>)",<%=i*100+50%>); 
	</script>
		<%
	
		end if
	rs.close
Next
%>
<script src="js/jquery.js"></script>
<script>
function backrow(divid){
	var thisdivhtml = $("#div"+divid).html();
	opener.addrowWin(thisdivhtml);	
}

function closewin(){
	window.location = "WIN_EmpTree_Do1.asp?BossNo=<%=BossEmpNo%>";
}


setTimeout("closewin()",<%=(i+1)*100+50%>); 
</script>
<!--#include file="inc/Close_Connection.asp"-->