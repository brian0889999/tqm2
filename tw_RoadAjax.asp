<!--#include file="inc/Common.asp"-->
<!--#include file="inc/Func.asp"-->
<%
Response.Charset="Big5"

level=requesT("level")
City=request("City")
Area=request("Area")


select case cdbl(level)
	case 1
		SQLSTR = " select distinct(Area) Area " & vbcrlf 
		SQLSTR = SQLSTR & " from tw_Road " & vbcrlf 
		SQLSTR = SQLSTR & " where City='"&City&"' " & vbcrlf 
		SQLSTR = SQLSTR & " order by 1 " & vbcrlf
		rs.open sqlstr,Objconn,3,1
		
			backstr = "<select name='Area' class='FormText' onchange='doRoad(document.getElementById(""cityId"").value,this.value);' id='Area'>"
			backstr = backstr & "<Option value=''></Option>"			
			If rs.recordcount > 0 Then
				rs.moveFirst
				do while not rs.eof
					backstr = backstr & "<Option value='"&rs("Area")&"'>"&rs("Area")&"</Option>"								
					rs.MoveNext
				Loop
			end if
			backstr = backstr & "</select>"
		rs.close
	case 2
		SQLSTR = " select distinct(Roads) Roads " & vbcrlf 
		SQLSTR = SQLSTR & " from tw_Road " & vbcrlf 
		SQLSTR = SQLSTR & " where City='"&City&"' and Area='"&Area&"' " & vbcrlf 
		SQLSTR = SQLSTR & " order by 1 " & vbcrlf
		rs.open sqlstr,Objconn,3,1
			backstr = "<select name='Roads' class='FormText' id='Road'>"
			backstr = backstr & "<Option value=''></Option>"			
			If rs.recordcount > 0 Then
				rs.moveFirst
				do while not rs.eof
					backstr = backstr & "<Option value='"&rs("Roads")&"'>"&rs("Roads")&"</Option>"								
					rs.MoveNext
				Loop
			end if
			backstr = backstr & "</select>"
		rs.close
		
end select



'返回之資料值
response.write "#@#SPANID#:#" & spanid
response.write "#@#BACKSTR#:#" & backstr
response.write "#@#ERROR#:#" & ErrorSTR
%>
<!--#include file="inc/Close_Connection.asp"-->

