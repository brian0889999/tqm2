<!--#include file="inc/Common.asp"-->
<%
ID = request("account_id")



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





'使用新密碼登入
Checkstr1="SELECT * FROM vw_EipMembers WHERE Account_ID='"&ID&"' "
rs.open Checkstr1,Objconn,3,1
	If rs.recordcount > 0 Then
		success = true

		Session("UID")=rs("Account_ID")
		Session("UName")=rs("Name")
		Session("EmpNo")=rs("EmpId")
		Session("GROUP_ID")=1
		
		CheckAuth = cdbl("0"&rs("CheckAuth"))
		
		select case CheckAuth
			case 0
				Session("Auth") = 0
				Session("CheckAdmin") = false
			case 1
				Session("Auth") = 1	
				Session("CheckAdmin") = true
			case 2
				Session("Auth") = 2			
				Session("CheckAdmin") = true				
		end select
		
		CheckAdmin = Session("CheckAdmin")
		Auth = Session("Auth")

		response.Cookies("Auth") = Auth		
		response.Cookies("CheckAdmin") = CheckAdmin
		response.Cookies("UID") = rs("Account_ID")
		response.Cookies("UName") = rs("Name")
		response.Cookies("EmpNo") = rs("EmpId")
		response.Cookies("GROUP_ID") = 1
		
		
		Default_Page = "My_Page"
	Else
		response.Write "請先登入EIP!!"
		response.end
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
