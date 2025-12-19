<!--#include file="inc/Common.asp"-->
<%

Function GetFieldValue(TableName,WhereStr,FieldName)
	'ConnNM:使用之UDL名稱
	'TableName:資料表格名稱
	'wherestr:條件式
	'FieldName:欲取得欄位
	'Example:SerialID=GetFieldValue("web_eip","afs_flow","SerialID='abcde'","Status")
	Set FunOBJconn = Server.CreateObject("ADODB.Connection")
	FunOBJconn.Open DBConnSTR
	Set FunRS = Server.CreateObject("ADODB.RecordSet")
	IF WhereStr="" Then
		FinalWhereStr = ""
	ELSE
		FinalWhereStr = " WHERE " & WhereStr
	End IF
 	FunStr = "SELECT " & FieldName & " FROM " & TableName & FinalWhereStr
	'response.write funstr
	FunRS.Open FunStr,FunOBJconn,3,1
		IF FunRS.recordcount > 0 Then
			GetFieldValue = FunRS(0)
		ELSE
			GetFieldValue = ""
		End IF
	FunRS.Close
	FunOBJconn.Close
	Set FunRS = nothing
	Set FunOBJconn = nothing
End Function


Function checkhack(keystr)
	checkstr = replace(keystr,"'","")
	checkstr = replace(keystr,"%","")
	checkhack = checkstr
End Function


success = false
doPage = false

Default_Page = "My_Page"
MEMB_ID=Request("MEMB_ID")
PASSWORD=Request("PassWord")
transurl=Request("transurl")

'使用新密碼登入
Checkstr1="SELECT *,(select group_auth from groups where group_id=Members.group_id) as group_auth FROM Members WHERE Login_ID='"&checkhack(MEMB_ID)&"' and Login_PW='" & checkhack(PASSWORD) & "'"
rs.open Checkstr1,Objconn,3,1
	If rs.recordcount > 0 Then
		success = true
		Session("UID")=rs("Login_ID")
		Session("UName")=rs("Full_Name")
		Session("GROUP_ID")=rs("GROUP_ID")
		
		Group_Auth = cdbl(rs("Group_Auth"))
		
		select case Group_Auth
			case 0
				Session("Auth") = 0
				Session("SysAdmin") = false
			case 1
				Session("Auth") = 1	
				Session("SysAdmin") = false
			case 2
				Session("Auth") = 2			
				Session("SysAdmin") = true				
		end select
		
		SysAdmin = Session("SysAdmin")
		Auth = Session("Auth")

		Default_Page = "My_Page"
	Else
		success = false
		errstr = "帳號密碼核對不符!!請重新登入!!"
	End IF
rs.Close

'response.end


IF success Then
	IF transurl&""="" Then
		response.redirect "index.asp?p=" & Default_Page
	ELSE
		response.redirect transurl
	END IF
Else
	%>
<Script>
alert("<%=errstr%>");
history.go(-1);
</Script>	
	<%
End IF

%>
<!--#include file="inc/CLOSE_Connection.asp"-->
