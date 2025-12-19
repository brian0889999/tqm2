<!--#Include File="inc/common.asp"-->
<!--#Include File="inc/Func.asp"-->

<%
'刪除群組
IF Request("act")="del" Then
	IF Request("UNIQID")="" Then
		UNIQID = -1
	ELSE
		UNIQID = Request("UNIQID")
	END IF



	DELSTR = "DELETE FROM Hospital WHERE UNIQID in ("&UNIQID&")"
	Objconn.Execute(DELSTR)
	response.Write "<Script>alert(""刪除成功!!"");window.location=""index.asp?p=Hospital_List"";</Script>"
	response.end
End IF



UNIQID = requesT("UNIQID")
Hos_Name=Request("Hos_Name")
Hos_ID=Request("Hos_ID")
act = Request("act")


IF Hos_Name&""="" or Hos_ID&""="" Then
		%>
		<Script>
		alert("所有*號欄位都必須要填寫喔!!");
		history.back();
		</Script>
		<%
		response.end
End IF




IF act="add" Then
CHECKSTR = "SELECT count(*) FROM Hospital WHERE Hos_ID='"&Hos_ID&"' "
rs.Open CHECKSTR,Objconn,3,1
	IF cint(rs(0))>0 Then
		%>
		<Script>
		alert("醫院代號重複，請重新輸入!!");
		history.back();
		</Script>
		<%
		response.end
	ELSE
		
	End IF
rs.Close
End IF

		
'更新資料庫
Tablenm="Hospital"
application.lock

IF act="add" Then
	rs.open ""& Tablenm &"", Objconn, 2, 3
	rs.addnew
	rs("CREATE_DT")=thisDateTime()
	rs("CREATE_USER")=Session("UID")
	
ELSE
	UNIQID=Request("UNIQID")
	rs.open "SELECT * FROM Hospital WHERE UNIQID="&UNIQID,Objconn,2,3
	rs("UPDATE_DT")=thisDateTime()
	rs("UPDATE_USER")=Session("UID")
	
End IF


rs("Hos_ID")=Hos_ID
rs("Hos_Name")=Hos_Name
				
rs.update
rs.close
application.unlock		


%>
<Script>
//alert("檢舉成功!感謝您的填單回報!");
window.location="index.asp?p=Hospital_List";
</Script>
<!--#Include File="inc/Close_Connection.asp"-->