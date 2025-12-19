<!--#Include File="inc/common.asp"-->
<!--#Include File="inc/Func.asp"-->

<%



UNIQID		=FunSplit(Request("UNIQID"),", ")
IsCheck		=FunSplit(Request("IsCheck"),", ")
Login_ID	=FunSplit(Request("Login_ID"),", ")
Login_PW	=FunSplit(Request("Login_PW"),", ")
Group_ID	=FunSplit(Request("Group_ID"),", ")
Full_Name	=FunSplit(Request("Full_Name"),", ")
ENABLED_FLAG=FunSplit(Request("ENABLED_FLAG"),", ")
act = Request("act")

docnt = 0
For i=0 to Ubound(UNIQID)
	doflag = true
	
	If cdbl(IsCheck(i))=1 Then
		docnt = docnt + 1
		select case act 
			case "edit"
			
				IF Login_ID(i)&"">"" Then
					IF cint(getfieldvalue("Members","login_id='"&login_ID(i)&"' and uniqid<>"&uniqid(i),"count(*)"))>0 Then
						doflag = false
						errstr = errstr & "『 " & getfieldvalue("Members","uniqid="&uniqid(i),"empnm") & " 』的登入帳號【"&login_id(i)&"】與別人重複，該筆資料將不會更新!!\n"
					End IF
				End IF
				
				IF doflag Then	
					'更新資料庫
					Tablenm="Members"
					application.lock
					
					rs.open "SELECT * FROM Members WHERE UNIQID="&UNIQID(i),Objconn,2,3
					rs("UPDATE_DT")=thisDateTime()
					rs("UPDATE_USER")=Session("UID")
					
					IF Group_ID(i)&""="" Then
						rs("Group_ID")= NULL
					ELSE
						rs("Group_ID")=Group_ID(i)
					ENd IF
					
					rs("Full_Name")=trim(Full_Name(i))
					rs("Login_ID")=Login_ID(i)
					rs("Login_PW")=Login_PW(i)
					rs("ENABLED_FLAG")=ENABLED_FLAG(i)
							
					rs.update
					rs.close
					application.unlock		
				End IF
					
			
			
			case "del"
	
				delstr = "delete From Members where UNIQID = "&UNIQID(i)
				Objconn.Execute(delstr)
			
		end select

	End IF

Next



%>
<Script>
alert("共 【<%=docnt%>】 筆資料更新成功!!");
window.location="index.asp?p=Members_List";
</Script>
<!--#Include File="inc/Close_Connection.asp"-->