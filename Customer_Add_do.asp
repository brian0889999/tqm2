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


	DELSTR = "DELETE FROM Customer WHERE UNIQID in ("&UNIQID&")"
	Objconn.Execute(DELSTR)
	
	IF Request("searchKey")&"">"" Then
		call DoSearchKey(Request("searchKey"))
	ELSE
		response.Write "<Script>alert(""刪除成功!!"");window.location=""index.asp?p=Customer_List"";</Script>"
		response.end
	End IF
End IF





CUSTID = Request("CUSTID")
CUSTNM = Request("CUSTNM")
LoginID = Request("LoginID")
LoginPW = REquest("LoginPW")

oldCustID = Request("oldCustID")

act = Request("act")


IF CUSTID="" or CUSTNM="" or LoginID="" or LoginPW="" Then
		%>
		<Script>
		alert("所有*號欄位都必須要填寫喔!!");
		history.back();
		</Script>
		<%
		response.end
End IF


IF act="add" Then
	
ELSE
	querystr = " AND UNIQID<>" & Request("UNIQID")
End IF

CHECKSTR = "SELECT count(*) FROM Customer WHERE CustID='"&CustID&"' " & querystr
rs.Open CHECKSTR,Objconn,3,1
	IF cint(rs(0))>0 Then
		%>
		<Script>
		alert("客戶 編號 重複，請重新輸入!!");
		history.back();
		</Script>
		<%
		response.end
	ELSE
		
	End IF
rs.Close

CHECKSTR = "SELECT count(*) FROM Customer WHERE LoginID='"&LoginID&"' " & querystr
rs.Open CHECKSTR,Objconn,3,1
	IF cint(rs(0))>0 Then
		%>
		<Script>
		alert("客戶 登入ID 重複，請重新輸入!!");
		history.back();
		</Script>
		<%
		response.end
	ELSE
		
	End IF
rs.Close


	
'更新資料庫
Tablenm="Customer"
application.lock

IF act="add" Then
	rs.open ""& Tablenm &"", Objconn, 2, 3
	rs.addnew
	rs("CREATE_DT")=thisDateTime()
	rs("CREATE_USER")=Session("UID")
	
ELSE
	UNIQID=Request("UNIQID")
	rs.open "SELECT * FROM "&Tablenm&" WHERE UNIQID="&UNIQID,Objconn,2,3
	rs("UPDATE_DT")=thisDateTime()
	rs("UPDATE_USER")=Session("UID")
	
End IF

rs("CUSTID")=CUSTID
rs("CUSTNM")=CUSTNM
rs("LoginID")=LoginID
rs("LoginPW")=LoginPW
				
rs.update
rs.close
application.unlock		




IF Request("searchKey")&"">"" Then
	call DoSearchKey(Request("searchKey"))
ELSE
	%>
	<Script>
	//alert("檢舉成功!感謝您的填單回報!");
	window.location="index.asp?p=Customer_List";
	</Script>
	<%
End IF
%>
<!--#Include File="inc/Close_Connection.asp"-->