<!--#Include File="inc/common.asp"-->
<!--#Include File="inc/Func.asp"-->

<%



UNIQID		=FunSplit(Request("UNIQID"),", ")
IsCheck		=FunSplit(Request("IsCheck"),", ")
act = Request("act")

docnt = 0
For i=0 to Ubound(UNIQID)
	doflag = true
	
	If cdbl(IsCheck(i))=1 Then
		docnt = docnt + 1
		select case act 
			case "del"
				
				delstr = "delete from Case_Basic where UNIQID = "&UNIQID(i)
				Objconn.Execute(delstr)
			
		end select

	End IF

Next



%>
<Script>
alert("共 【<%=docnt%>】 筆資料刪除成功!!");
window.location="index.asp?p=Case_List";
</Script>
<!--#Include File="inc/Close_Connection.asp"-->