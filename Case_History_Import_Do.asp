<%Response.Charset = "big5"%>
<!--#include File="inc/Common.asp"-->
<!--#include File="inc/Func.asp"-->
<style type="text/css">
<!--
@import url("style/DIS.css");
-->
</style>
<Div style="margin:10px;">
<%
Set rs2 = Server.CreateObject("ADODB.RecordSet")
Set rs3 = Server.CreateObject("ADODB.RecordSet")

Objconn.BeginTrans
'On Error Resume Next


Set fs = Server.Createobject("scripting.filesystemobject")
'response.write Server.MapPath("upload\"&Request("filename"))
if Not fs.fileexists(Server.MapPath("upload\"&Request("filename"))) then
	response.Write "資料匯入錯誤：檔案不存在。"
	Objconn.RollbackTrans
	response.end
end if




Dim objFSO, objTextFile
Dim sRead, sReadLine, sReadAll

Set objFSO = CreateObject("Scripting.FileSystemObject")
'response.write Server.MapPath("/bis")
'sresponse.end
Set objTextFile = objFSO.CreateTextFile(Server.MapPath("upload")&"\Schema.ini", True)

objTextFile.WriteLine "["&Request("filename")&"]"
objTextFile.WriteLine "Format=CsvDelimited "
objTextFile.WriteLine "ColNameHeader=True"
objTextFile.WriteLine "MaxScanRows=2"
objTextFile.WriteLine "Col1=案件編號 Text"
objTextFile.WriteLine "Col2=救護編號 Text"
objTextFile.WriteLine "Col3=出勤分隊 Text"
objTextFile.WriteLine "Col4=使用時間 Text"
objTextFile.WriteLine "Col5=患者姓名 Text"
objTextFile.WriteLine "Col6=身份證字號 Text"
objTextFile.WriteLine "Col7=使用地點 Text"
objTextFile.WriteLine "Col8=地址 Text"
objTextFile.WriteLine "Col9=使用事實 Text"
objTextFile.WriteLine "Col10=送往醫院 Text"
objTextFile.WriteLine "Col11=繳款截止日 Text"
objTextFile.Close


CSVDBConnSTR = "Provider=MSDASQL;" & _
			"Driver={Microsoft Text Driver (*.txt; *.csv)};" & _
			"DBQ=" & Server.MapPath("upload") &";"

Set CSVObjconn = Server.CreateObject("ADODB.Connection")
CSVObjconn.Open CSVDBConnSTR
Set rs2= Server.CreateObject("ADODB.RecordSet")

'response.write Server.MapPath("upload")
'response.end

TableNM = Request("filename")

SQLSTR = "SELECT * FROM [" & TableNM & "] where [案件編號] >'' "

rs2.Open SQLSTR,CSVObjconn,3,1
	If rs2.recordcount > 0 Then
		DataArray = rs2.GetRows()
	end if
rs2.close


'response.write SQLSTR
'response.end		
		
editcnt = 0
addcnt = 0
ErrorCnt = 0

	for row = 0  to Ubound(DataArray,2)	
	
		Text1 = DataArray(0,row)
		Text2 = DataArray(1,row)
		Text3 = DataArray(2,row)
		Text4 = DataArray(3,row)
		Text5 = DataArray(4,row)
		Text6 = DataArray(5,row)
		Text7 = DataArray(6,row)
		Text8 = DataArray(7,row)
		Text9 = DataArray(8,row)
		Text10 = DataArray(9,row)
		Text11 = DataArray(10,row)
		
		
		
			icount = icount + 1
			ErrorSTR = ""
			IF trim(Text1)&"">"" Then
				
				sqlstr = "select count(*) from Case_Basic where BankCaseNo='"&trim(Text1)&"' "
				rs2.open sqlstr,objconn,3,1
					If cdbl(rs2(0))>0 then
						dostr = "更新"
						editcnt = editcnt + 1
						act = "edit"					
					else
						dostr = "新增"
						addcnt = addcnt + 1
						act = "add"
					end if
				rs2.close
				
				IF ErrorSTR = "" Then
										
										
					If act = "add" then
					
						CaseDtArray = split(trim(Text4)," ")
					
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
						sqlInsert = sqlInsert & ","&FnSQL(trim(Text1),0)&" " & vbcrlf
						sqlInsert = sqlInsert & ","&FnSQL(trim(Text2),0)&" " & vbcrlf
						sqlInsert = sqlInsert & ","&FnSQL(trim(Text3),0)&" " & vbcrlf
						sqlInsert = sqlInsert & ","&FnSQL(trim(CaseDtArray(0)),2)&" " & vbcrlf
						sqlInsert = sqlInsert & ","&FnSQL(trim(CaseDtArray(1)),0)&" " & vbcrlf
						sqlInsert = sqlInsert & ","&FnSQL(trim(Text5),0)&" " & vbcrlf
						sqlInsert = sqlInsert & ","&FnSQL(trim(Text6),0)&" " & vbcrlf
						sqlInsert = sqlInsert & ","&FnSQL(trim(Text7),0)&" " & vbcrlf
						sqlInsert = sqlInsert & ","&FnSQL(trim(Text8),0)&" " & vbcrlf
						sqlInsert = sqlInsert & ","&FnSQL(trim(Text9),0)&" " & vbcrlf
						sqlInsert = sqlInsert & ","&FnSQL(trim(Text10),0)&" " & vbcrlf
						sqlInsert = sqlInsert & ","&FnSQL(trim(Text11),2)&" " & vbcrlf
						sqlInsert = sqlInsert & " ) " & vbcrlf		
						'response.write sqlInsert
						Objconn.Execute(sqlInsert)				
						
						
						BankCaseNo = trim(Text1)
						PayAmt = 1800
						PayLimitDate = dt2int(trim(Text11))
						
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
						updatestr = updatestr & " where BankCaseNo='"&trim(Text1)&"' " & vbcrlf
						Objconn.Execute(updatestr)		
						

					ELSE
					
						updatestr = "update Case_Basic set UPDATE_DT="&FnSQL(thisDateTime(),2)&" " & vbcrlf
						updatestr = updatestr & ",UPDATE_USER="&FnSQL(Session("UID"),0)&" " & vbcrlf

						updatestr = updatestr & ",CaseNo ="&FnSQL(trim(Text2),0)&" " & vbcrlf
						updatestr = updatestr & ",UnitName ="&FnSQL(trim(Text3),0)&" " & vbcrlf
						updatestr = updatestr & ",CaseDate ="&FnSQL(trim(CaseDtArray(0)),2)&" " & vbcrlf
						updatestr = updatestr & ",CaseTime ="&FnSQL(trim(CaseDtArray(1)),0)&" " & vbcrlf
						
						updatestr = updatestr & ",UserName	="&FnSQL(trim(Text5),0)&" " & vbcrlf
						updatestr = updatestr & ",UserID	="&FnSQL(trim(Text6),0)&" " & vbcrlf
						updatestr = updatestr & ",Address	="&FnSQL(trim(Text7),0)&" " & vbcrlf
						updatestr = updatestr & ",UserAddress	="&FnSQL(trim(Text8),0)&" " & vbcrlf
						updatestr = updatestr & ",Reason	="&FnSQL(trim(Text9),0)&" " & vbcrlf
						updatestr = updatestr & ",Hospital	="&FnSQL(trim(Text10),0)&" " & vbcrlf
						updatestr = updatestr & ",BankPayLimitDate	="&FnSQL(trim(Text11),2)&" " & vbcrlf						
						
						updatestr = updatestr & " where BankCaseNo="&FnSQL(trim(Text1),0)&" "
						'response.write updatestr
						Objconn.Execute(updatestr)
					
					ENd IF
			
					showDesc = "『 " & dostr & " 』成功。"
					
				ELSE
					showDesc = "『 " & dostr & " 』失敗：<font class=""cool"">" & ErrorSTR & "</font>"
					
				End IF
			
				response.write "第 " & right("000"&icount,4) & " 筆資料 -->" & showDesc & "<br>"
			
			End IF
	Next


Set fs = Server.Createobject("scripting.filesystemobject")
'response.write Server.MapPath("upload\"&Request("filename"))
if fs.fileexists(Server.MapPath("upload\"&Request("filename"))) then
	fs.Deletefile(Server.MapPath("upload\"&Request("filename")))
end if

if fs.fileexists(Server.MapPath("upload\schema.ini")) then
	fs.Deletefile(Server.MapPath("upload\schema.ini"))
end if



'程式無誤才寫入資料庫
IF err.Number<>0 Then
	ErrorHTML = "<div style='background:#CCCCCC;'><span style='font-weight:bold;color:#CC0000'>"&ErrorSTR&" ERROR:Line("&Err.Line&"):" & Err.Description  & "</B></span></div>"
	Objconn.RollbackTrans
	
	response.write "資料存取錯誤!!此次匯入全部不寫入。" & ErrorHTML
	response.end
ELSE

	ObjConn.CommitTrans
ENd IF



%>
</Div>
<div style="margin:10px;font-weight:bold;">總計：新增資料：<font color="#CC0000"><%=addcnt%></font> 筆、更新資料 <font color="#CC0000"><%=editcnt%></font> 筆。</div>

<Script>
//alert("匯入成功!!\n。");
//window.location = "index.asp?p=Employee_Import&subtab=<%=Session("subtab")%>"
</Script>
<!--#Include File="inc/Close_Connection.asp"-->