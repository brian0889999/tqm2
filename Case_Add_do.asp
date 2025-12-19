<!--#Include File="inc/common.asp"-->
<!--#Include File="inc/Func.asp"-->
<%

UNIQID 		= Request("UNIQID")
BankCaseNo  = Request("BankCaseNo")
CaseNo  	= Request("CaseNo")
UnitName  	= Request("UnitName")
CaseDate  	= Request("CaseDate")
CaseTime  	= Request("CaseTime")
UserName  	= Request("UserName")
UserID 		= Request("UserID")
Address  	= Request("Address")
UserAddress = Request("UserAddress")
Reason  	= Request("Reason")
Hospital  	= Request("Hospital")
BankPayLimitDate  = Request("BankPayLimitDate")
act = RequesT("act")


IF trim(CaseDate&"">"") Then
	IF Not IsDate(CaseDate) Then
		ErrSTR = ErrSTR & "【使用日期】格式輸入錯誤!!\n"
	End IF
ENd IF

IF trim(CaseTime&"">"") Then
	IF Not IsDate(CaseTime) Then
		ErrSTR = ErrSTR & "【使用時間】格式輸入錯誤!!\n"
	End IF
ENd IF

IF trim(BankPayLimitDate&"">"") Then
	IF Not IsDate(BankPayLimitDate) Then
		ErrSTR = ErrSTR & "【繳款截止日】格式輸入錯誤!!\n"
	End IF
ENd IF



act = Request("act")


IF trim(BankCaseNo&"")="" or trim(CaseNo&"")="" or trim(BankPayLimitDate&"")="" or trim(BankPayLimitDate&"")="" or trim(UserName&"")="" or trim(UserID&"")="" or trim(CaseDate&"")="" or trim(CaseTime&"")="" Then
		%>
		<Script>
		alert("所有*號欄位都必須要填寫喔!!");
		history.back();
		</Script>
		<%
		response.end
End IF

IF act="add" Then
	'檢查案件是否重複
	sqlstr = "select count(*) from case_basic where BankCaseNo='"&BankCaseNo&"'"
	rs.open sqlstr,Objconn,3,1
		IF cdbl(rs(0))>0 Then
			ErrSTR = ErrSTR & "【案件編號】已存在，請重新確認!!\n"
		end if
	rs.close
	
	'檢查案件是否重複
	sqlstr = "select count(*) from case_basic where CaseNo='"&CaseNo&"'"
	rs.open sqlstr,Objconn,3,1
		IF cdbl(rs(0))>0 Then
			ErrSTR = ErrSTR & "【救護編號】已存在，請重新確認!!\n"
		end if
	rs.close
	
End IF


IF ErrSTR&"">"" Then
		%>
		<Script>
		alert("<%=ErrSTR%>");
		history.back();
		</Script>
		<%
		response.end	
End if



SELECT CASE Request("act")
	CASE "add"
		
		
		  sqlInsert = " INSERT INTO Case_Basic ( CREATE_USER " & vbcrlf
		  sqlInsert = sqlInsert & ",CREATE_DT  " & vbcrlf
		  sqlInsert = sqlInsert & ",BankCaseNo  " & vbcrlf
		  sqlInsert = sqlInsert & ",CaseNo  " & vbcrlf
		  sqlInsert = sqlInsert & ",UnitName  " & vbcrlf
		  sqlInsert = sqlInsert & ",CaseDate  " & vbcrlf
		  sqlInsert = sqlInsert & ",CaseTime  " & vbcrlf
		  sqlInsert = sqlInsert & ",UserName  " & vbcrlf
		  sqlInsert = sqlInsert & ",UserID  " & vbcrlf
		  sqlInsert = sqlInsert & ",Address  " & vbcrlf
		  sqlInsert = sqlInsert & ",UserAddress  " & vbcrlf
		  sqlInsert = sqlInsert & ",Reason  " & vbcrlf
		  sqlInsert = sqlInsert & ",Hospital  " & vbcrlf
		  sqlInsert = sqlInsert & ",BankPayLimitDate  " & vbcrlf
		  sqlInsert = sqlInsert & ") VALUES ( "&FnSQL(Session("UID"),0)&" " & vbcrlf
		  sqlInsert = sqlInsert & ","&FnSQL(thisDateTime(),2)&"  " & vbcrlf
		  sqlInsert = sqlInsert & ","&FnSQL(trim(BankCaseNo),0)&" " & vbcrlf
		  sqlInsert = sqlInsert & ","&FnSQL(trim(CaseNo),0)&" " & vbcrlf
		  sqlInsert = sqlInsert & ","&FnSQL(trim(UnitName),0)&" " & vbcrlf
		  sqlInsert = sqlInsert & ","&FnSQL(trim(CaseDate),2)&" " & vbcrlf
		  sqlInsert = sqlInsert & ","&FnSQL(trim(CaseTime),0)&" " & vbcrlf
		  sqlInsert = sqlInsert & ","&FnSQL(trim(UserName),0)&" " & vbcrlf
		  sqlInsert = sqlInsert & ","&FnSQL(trim(UserID),0)&" " & vbcrlf
		  sqlInsert = sqlInsert & ","&FnSQL(trim(Address),0)&" " & vbcrlf
		  sqlInsert = sqlInsert & ","&FnSQL(trim(UserAddress),0)&" " & vbcrlf
		  sqlInsert = sqlInsert & ","&FnSQL(trim(Reason),0)&" " & vbcrlf
		  sqlInsert = sqlInsert & ","&FnSQL(trim(Hospital),0)&" " & vbcrlf
		  sqlInsert = sqlInsert & ","&FnSQL(trim(BankPayLimitDate),2)&" " & vbcrlf
		  sqlInsert = sqlInsert & " ) " & vbcrlf		
		  'response.write sqlInsert
		  Objconn.Execute(sqlInsert)				
		  
		  
		  BankCaseNo = trim(BankCaseNo)
		  PayAmt = 1800
		  PayLimitDate = dt2int(trim(BankPayLimitDate))
		  
		  BankAccount = FnGetBankAccount(BankCaseNo,PayLimitDate,PayAmt) 

		  '產生超商條碼
		  Num1Sum = 0
		  Num2Sum = 0
		  
		  IF PayLimitDate<= 20121231 then
			  barcode1str = "639"
		  else
			  barcode1str = "6FA"
		  end if
		  barcode1str = "6FA"
		  
		  '民國年繳款截止日
		  YYMMDD = right("00"&(cdbl(left(PayLimitDate,4))-1911),2) & right(PayLimitDate,4)
		  BarCode1 = YYMMDD & barcode1str
		  
		  for x=1 to len(BarCode1)
			  if (x mod 2) = 1 then
				  Num1Sum = Num1Sum + GetBarCodeNum(Mid(BarCode1,x,1))
			  else
				  Num2Sum = Num2Sum + GetBarCodeNum(Mid(BarCode1,x,1))
			  end if
		  Next
		  
		  BarCode2 = "21343" & right("00000000000"&BankCaseNo,11)
		  BarCode2 = BankAccount

		  for x=1 to len(BarCode2)
			  if (x mod 2) = 1 then
				  Num1Sum = Num1Sum + GetBarCodeNum(Mid(BarCode2,x,1))
			  ELSE
				  Num2Sum = Num2Sum + GetBarCodeNum(Mid(BarCode2,x,1))
			  end if
		  Next


		  BarCode3_1 = left(YYMMDD,4)
		  for x=1 to len(BarCode3_1)
			  if (x mod 2) = 1 then
				  Num1Sum = Num1Sum + GetBarCodeNum(Mid(BarCode3_1,x,1))
			  ELSE
				  Num2Sum = Num2Sum + GetBarCodeNum(Mid(BarCode3_1,x,1))
			  end if
		  Next

		  
		  BarCode3_3 = right("000000000"&PayAmt,9)
		  for x=1 to len(BarCode3_3)
			  if (x mod 2) = 1 then
				  Num1Sum = Num1Sum + GetBarCodeNum(Mid(BarCode3_3,x,1))
			  ELSE
				  Num2Sum = Num2Sum + GetBarCodeNum(Mid(BarCode3_3,x,1))
			  end if
		  Next

		  select case (Num1Sum mod 11)
			  case 0
				  BarCode3_21 = "A"
			  case 10
				  BarCode3_21 = "B"
			  case else
				  BarCode3_21 = Num1Sum mod 11
		  end select

		  select case (Num2Sum mod 11)
			  case 0
				  BarCode3_22 = "X"
			  case 10
				  BarCode3_22 = "Y"
			  case else
				  BarCode3_22 = Num2Sum mod 11
		  end select

		  BarCode3 = BarCode3_1 & BarCode3_21 & BarCode3_22 & BarCode3_3

		  
		  updatestr = " UPDATE Case_Basic set BankAccount='"&BankAccount&"',Amt="&PayAmt&" " & vbcrlf
		  updatestr = updatestr & ",BarCode1	="&FnSQL(trim(BarCode1),0)&" " & vbcrlf
		  updatestr = updatestr & ",BarCode2	="&FnSQL(trim(BarCode2),0)&" " & vbcrlf
		  updatestr = updatestr & ",BarCode3	="&FnSQL(trim(BarCode3),0)&" " & vbcrlf
		  updatestr = updatestr & " where BankCaseNo='"&trim(BankCaseNo)&"' " & vbcrlf
		  Objconn.Execute(updatestr)			
	
	Case "edit"
	
		  updatestr = "update Case_Basic set UPDATE_DT="&FnSQL(thisDateTime(),2)&" " & vbcrlf
		  updatestr = updatestr & ",UPDATE_USER="&FnSQL(Session("UID"),0)&" " & vbcrlf
		  updatestr = updatestr & ",CaseNo 		="&FnSQL(trim(CaseNo),0)&" " & vbcrlf
		  updatestr = updatestr & ",UnitName 	="&FnSQL(trim(UnitName),0)&" " & vbcrlf
		  updatestr = updatestr & ",CaseDate 	="&FnSQL(trim(CaseDate),2)&" " & vbcrlf
		  updatestr = updatestr & ",CaseTime 	="&FnSQL(trim(CaseTime),0)&" " & vbcrlf
		  updatestr = updatestr & ",UserName	="&FnSQL(trim(UserName),0)&" " & vbcrlf
		  updatestr = updatestr & ",UserID		="&FnSQL(trim(UserID),0)&" " & vbcrlf
		  updatestr = updatestr & ",Address		="&FnSQL(trim(Address),0)&" " & vbcrlf
		  updatestr = updatestr & ",UserAddress	="&FnSQL(trim(UserAddress),0)&" " & vbcrlf
		  updatestr = updatestr & ",Reason		="&FnSQL(trim(Reason),0)&" " & vbcrlf
		  updatestr = updatestr & ",Hospital	="&FnSQL(trim(Hospital),0)&" " & vbcrlf
		  updatestr = updatestr & ",BankPayLimitDate	="&FnSQL(trim(BankPayLimitDate),2)&" " & vbcrlf						
		  updatestr = updatestr & " where BankCaseNo="&FnSQL(trim(BankCaseNo),0)&" "
		  'response.write updatestr
		  Objconn.Execute(updatestr)
		
		
END SELECT 


%>
<Script>
//alert("檢舉成功!感謝您的填單回報!");
window.location="index.asp?p=Case_List";
</Script>
<!--#Include File="inc/Close_Connection.asp"-->