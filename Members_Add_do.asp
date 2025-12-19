<!--#Include File="inc/common.asp"-->
<!--#Include File="inc/Func.asp"-->

<%

Login_Id=Request("Login_Id")
Login_PW=Request("Login_PW")
Full_Name=Request("Full_Name")
Group_ID=Request("Group_ID")
ENABLED_FLAG=Request("ENABLED_FLAG")
act = Request("act")
HOS_ID = Request("HOS_ID")


IF Login_Id&""="" or Login_PW&""="" or Full_Name&""="" or Group_ID&""="" Then
		%>
		<Script>
		alert("所有*號欄位都必須要填寫喔!!");
		history.back();
		</Script>
		<%
		response.end
End IF




IF act="add" Then
CHECKSTR = "SELECT count(*) FROM Members WHERE Login_Id='"&Login_Id&"' "
rs.Open CHECKSTR,Objconn,3,1
	IF cint(rs(0))>0 Then
		%>
		<Script>
		alert("登入帳號重複，請重新輸入!!");
		history.back();
		</Script>
		<%
		response.end
	ELSE
		
	End IF
rs.Close
End IF

		
'更新資料庫
Tablenm="Members"
application.lock

rs.open ""& Tablenm &"", Objconn, 2, 3
rs.addnew
rs("CREATE_DT")=thisDateTime()
rs("CREATE_USER")=Session("UID")

rs("Login_Id")=Login_Id
rs("Login_PW")=Login_PW
rs("Full_Name")=Full_Name
rs("ENABLED_FLAG")=ENABLED_FLAG
rs("GROUP_ID")=GROUP_ID
rs("HOS_ID")=HOS_ID
				
rs.update
rs.close
application.unlock		



%>
<Script>
//alert("檢舉成功!感謝您的填單回報!");
window.location="index.asp?p=Members_List";
</Script>
<!--#Include File="inc/Close_Connection.asp"-->