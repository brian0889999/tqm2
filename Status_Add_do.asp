<!--#Include File="inc/common.asp"-->
<!--#Include File="inc/Func.asp"-->

<%
'刪除選項
IF Request("act")="del" Then
	IF Request("UNIQID")="" Then
		UNIQID = -1
	ELSE
		UNIQID = Request("UNIQID")
	END IF
	DELSTR = "DELETE FROM STATUS_DESC WHERE UNIQID in ("&UNIQID&")"
	Objconn.Execute(DELSTR)
	response.Write "<Script>alert(""刪除成功!!"");window.location=""index.asp?p=STATUS_List&subtab=3"";</Script>"
	response.end
End IF


UNIQID=Request("UNIQID")
STATUS_VALUE=Request("STATUS")
STATUS_TYPE=Request("STATUS_TYPE")
NOTES=Request("NOTES")
DESCR=Request("DESCR")
SORT_ID=Request("SORT_ID")
IF SORT_ID="" Then
	SORT_ID=0
END IF
act = Request("act")


IF STATUS_VALUE="" or DESCR="" Then
		%>
		<Script>
		alert("所有*號欄位都必須要填寫喔!!");
		history.back();
		</Script>
		<%
		response.end
End IF



IF UNIQID<>"" Then
	QuerySTR = " AND UNIQID<>" & UNIQID
End IF
CHECKSTR = "SELECT count(*) FROM STATUS_DESC WHERE STATUS_TYPE="&STATUS_TYPE&" AND (STATUS='"&STATUS_VALUE&"' OR DESCR='"&DESCR&"') " & QuerySTR
rs.Open CHECKSTR,Objconn,3,1
	IF cint(rs(0))>0 Then
		%>
		<Script>
		alert("選項代碼或選項說明重複，請重新輸入!!");
		history.back();
		</Script>
		<%
		response.end
	ELSE
		
	End IF
rs.Close


'response.end		
'更新資料庫
Tablenm="STATUS_DESC"
application.lock

IF act="add" Then
	rs.open ""& Tablenm &"", Objconn, 2, 3
	rs.addnew
	rs("CREATE_DT")=thisDateTime()
	rs("CREATE_USER")=Session("UID")
	
ELSE
	UNIQID=Request("UNIQID")
	rs.open "SELECT * FROM STATUS_DESC WHERE UNIQID="&UNIQID,Objconn,2,3
	rs("UPDATE_DT")=thisDateTime()
	rs("UPDATE_USER")=Session("UID")
	
End IF

rs("STATUS_TYPE")=STATUS_TYPE
rs("STATUS")=STATUS_VALUE
rs("DESCR")=DESCR
rs("NOTES")=NOTES
rs("SORT_ID")=SORT_ID
rs("MODIFY_FLAG")=0
				
rs.update
rs.close
application.unlock		

%>
<Script>
//alert("檢舉成功!感謝您的填單回報!");
window.location="index.asp?p=Status_List&subtab=<%=Session("subtab")%>&STATUS_TYPE=<%=STATUS_TYPE%>";
</Script>
<!--#Include File="inc/Close_Connection.asp"-->