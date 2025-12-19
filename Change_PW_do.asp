<!--#Include File="inc/common.asp"-->
<!--#Include File="inc/Func.asp"-->

<%

'檢查原輸入密碼是否正確
IF cint(GetFieldValue("Members","Login_Id='"&Session("UID")&"' AND Login_PW='"&Request("OLD_PW")&"'","count(*)"))=0 Then
	%>
	<Script>
	alert("您輸入的原登入密碼錯誤!! 請重新輸入!!");
	history.go(-1);
	</Script>
	<%
	response.end
End IF

IF UCASE(trim(Request("NEW_ID")))<>UCASE(trim(Request("OLD_ID"))) Then

	IF cint(GetFieldValue("Members","Login_Id='"&Request("NEW_ID")&"'","count(*)"))>0 Then
		%>
		<Script>
		alert("您設定的 登入帳號 與別人重複!! 請重新輸入!!");
		history.go(-1);
		</Script>
		<%
		response.end
	End IF

End IF



'response.end		
'更新資料庫
Tablenm="Members"
application.lock

rs.open "SELECT * FROM Members WHERE Login_ID='"&Session("UID")&"'",Objconn,2,3

if Request("NEW_PW")&"">"" Then
	rs("Login_PW")=Request("NEW_PW")
End IF

rs("Login_ID")=Request("NEW_ID")
rs("Phone_No")=Request("Phone_No")
rs("Phone_Email")=Request("Email")
rs("UPDATE_USER")=Session("UID")
rs("UPDATE_DT")=ThisDateTime()	
				
rs.update
rs.close
application.unlock		


IF Request("NEW_ID")<>Request("OLD_ID") Then
%>
<Script>
alert("修改登入帳號成功! 請重新登入!!");
window.location="index.asp?logout=True";
</Script>
<%
ELSE
%>
<Script>
alert("資料修改成功!!");
window.location="index.asp?p=My_Page";
</Script>
<%
End IF
%>
<!--#Include File="inc/Close_Connection.asp"-->