<!--#include file="inc/Common.asp"-->
<!--#include file="inc/Func.asp"-->
<div><Img src="Images/loading.gif"></div>
<%response.Flush()%>
<%
BossNo = Request("BossNo")


	SQLSTR = " select a.* " & vbcrlf 
	SQLSTR = SQLSTR & " ,empnm = isnull((select empnm from vw_HRMembers where empno=SignBossNo),'') " & vbcrlf 
	SQLSTR = SQLSTR & " ,tilno =  isnull((select tilno from vw_HRMembers where empno=SignBossNo),'') " & vbcrlf 
	SQLSTR = SQLSTR & " from " & vbcrlf 
	SQLSTR = SQLSTR & " ( " & vbcrlf 
	SQLSTR = SQLSTR & " 	select a.PA_Level " & vbcrlf 
	SQLSTR = SQLSTR & " 	,dbo.fnTopman('"&BossNo&"',PA_Level) SignBossNo " & vbcrlf 
	SQLSTR = SQLSTR & " 	from " & vbcrlf 
	SQLSTR = SQLSTR & " 	( " & vbcrlf 
	SQLSTR = SQLSTR & " 		select '1' as PA_Level " & vbcrlf 
	SQLSTR = SQLSTR & " 		union all " & vbcrlf 
	SQLSTR = SQLSTR & " 		select '2'  " & vbcrlf 
	SQLSTR = SQLSTR & " 		union all " & vbcrlf 
	SQLSTR = SQLSTR & " 		select '3'  " & vbcrlf 
	SQLSTR = SQLSTR & " 		union all " & vbcrlf 
	SQLSTR = SQLSTR & " 		select '4'  " & vbcrlf 
	SQLSTR = SQLSTR & " 		union all " & vbcrlf 
	SQLSTR = SQLSTR & " 		select '5'  " & vbcrlf 
	SQLSTR = SQLSTR & " 	) a " & vbcrlf 
	SQLSTR = SQLSTR & " ) a " & vbcrlf 
	SQLSTR = SQLSTR & " order by PA_Level " & vbcrlf 


	'response.write sqlstr
	rs.open sqlstr,Objconn,3,1
		IF rs.recordcount > 0 Then
			rs.MoveFirst
			do while not rs.eof
				i=i+1
				tilnm = GetFieldValue("NS2F_1.wBOGA_SQL.dbo.Tilmsf","tilno='"&trim(rs("tilno"))&"'","tilnm")
			%>	
			<div id="div<%=i%>" style="display:none;">    
			
				<div>
					  <Div class="detailDiv" style="width:45px;"><Input type="text" name="PA_Level" style="width:45px;" value="<%=rs("PA_Level")%>" readonly></Div>
                      <Div class="detailDiv" style="width:100px;"><Input type="text" name="PA_tilnm" style="width:100px;cursor:hand;" class="FormText" id="TilnmSignfuncnt" readonly value="<%=trim(tilnm)%>"  onclick="changeBoss(funcnt);"></Div>
					  <Div class="detailDiv" style="width:70px;"><Input type="text" name="PA_empno" style="width:70px;cursor:hand;" class="FormText" id="EmonoSignfuncnt" readonly value="<%=trim(rs("SignBossNo"))%>" onclick="changeBoss(funcnt);"></Div>
					  <Div class="detailDiv" style="width:70px;"><Input type="text" name="PA_empnm" style="width:70px;cursor:hand;" class="FormText" id="EmonmSignfuncnt" readonly value="<%=trim(rs("empnm"))%>"  onclick="changeBoss(funcnt);"></Div>
					  <Div class="detailDiv" style="width:20px;"><Img src="Images/trash.gif" style="cursor:hand;" onclick="clearBoss(funcnt);"  /></Div>
                       <Input type="hidden" name="PA_tilno" id="TilnoSignfuncnt" readonly value="<%=trim(rs("tilno"))%>">
					   <Input type="hidden" name="PA_detUniq" value="0" >
				</Div>
			</Div>
			<script>
			//var thisdivhtml = $("#div<%=i%>").html();
			//opener.addrowWin(thisdivhtml);
			setTimeout("backrow(<%=i%>)",<%=i*100+50%>); 
			</script>
				<%
			
				rs.MoveNext
			Loop	
		end if
	rs.close





%>
<script src="js/jquery.js"></script>
<script>
function backrow(divid){
	var thisdivhtml = $("#div"+divid).html();
	opener.addrowWin2(thisdivhtml);	
}

function closewin(){
	window.close();
}


setTimeout("closewin()",<%=(i+1)*100+50%>); 
</script>
<!--#include file="inc/Close_Connection.asp"-->