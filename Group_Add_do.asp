<!--#Include File="inc/common.asp"-->
<!--#Include File="inc/Func.asp"-->

<%
'刪除群組
IF Request("act")="del" Then
	IF Request("GROUP_ID")="" Then
		GROUP_ID = -1
	ELSE
		GROUP_ID = Request("GROUP_ID")
	END IF

	CHECKCNT = "SELECT COUNT(*) FROM MEMBERS WHERE GROUP_ID in ("&GROUP_ID&") "
	rs.Open CHECKCNT,Objconn,3,1
		IF cint(rs(0))>0 Then
			response.Write "<Script>alert(""請先刪除選擇的群組下的成員，才能刪除資料喔!!"");history.back();</Script>"
			response.end
		End IF
	rs.Close



	DELSTR = "DELETE FROM GROUPS WHERE GROUP_ID in ("&GROUP_ID&")"
	Objconn.Execute(DELSTR)
	response.Write "<Script>alert(""刪除成功!!"");window.location=""index.asp?p=Group_List&subtab=2"";</Script>"
	response.end
End IF




ENABLE_FLAG=Request("ENABLE_FLAG")
GROUP_NM=Request("GROUP_NM")
Group_Auth=Request("Group_Auth")
PAGE_ID=split(Request("PAGE_ID"),", ")
PAGE_AUTH=split(Request("PAGE_AUTH"),", ")
SORT_ID=Request("SORT_ID")
IF SORT_ID="" Then
	SORT_ID=0
END IF
act = Request("act")


IF GROUP_NM="" Then
		%>
		<Script>
		alert("所有*號欄位都必須要填寫喔!!");
		history.back();
		</Script>
		<%
		response.end
End IF




IF act="add" Then
CHECKSTR = "SELECT count(*) FROM GROUPS WHERE GROUP_NM='"&GROUP_NM&"' "
rs.Open CHECKSTR,Objconn,3,1
	IF cint(rs(0))>0 Then
		%>
		<Script>
		alert("群組名稱重複，請重新輸入!!");
		history.back();
		</Script>
		<%
		response.end
	ELSE
		
	End IF
rs.Close
End IF

		
'更新資料庫
Tablenm="GROUPS"
application.lock

IF act="add" Then
	rs.open ""& Tablenm &"", Objconn, 2, 3
	rs.addnew
	rs("CREATE_DT")=thisDateTime()
	rs("CREATE_USER")=Session("UID")
	
ELSE
	GROUP_ID=Request("GROUP_ID")
	rs.open "SELECT * FROM GROUPS WHERE GROUP_ID="&GROUP_ID,Objconn,2,3
	rs("UPDATE_DT")=thisDateTime()
	rs("UPDATE_USER")=Session("UID")
	
End IF


rs("GROUP_NM")=GROUP_NM
rs("GROUP_AUTH")=Group_Auth
rs("SORT_ID")=SORT_ID
rs("ENABLE_FLAG")=ENABLE_FLAG
				
rs.update
rs.close
application.unlock		

GROUPID = GetFieldValue("GROUPS","GROUP_NM='"&Group_NM&"'","GROUP_ID")


DELETESTR = "DELETE FROM GROUPS_AUTH WHERE GROUP_ID=" & GROUPID
'response.write DELETESTR
'response.end 
Objconn.Execute(DELETESTR)
Set rs2 = Server.CreateObject("ADODB.RecordSet")
For i=0 to UBound(PAGE_ID)
	IF cint(trim(PAGE_AUTH(i)))>0 Then
		
		Tablenm="GROUPS_AUTH"
		application.lock
		
		rs.open ""& Tablenm &"", Objconn, 2, 3
		rs.addnew
		rs("GROUP_ID")=GROUPID
		rs("PAGE_ID")=trim(PAGE_ID(i))
		rs("PAGE_AUTH")=trim(PAGE_AUTH(i))
		
		rs.update
		rs.close
		application.unlock		
		
	End IF
Next





%>
<Script>
//alert("檢舉成功!感謝您的填單回報!");
window.location="index.asp?p=Group_List";
</Script>
<!--#Include File="inc/Close_Connection.asp"-->