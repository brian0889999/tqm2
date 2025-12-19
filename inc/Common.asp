<%
'資料庫連結
DBSource = "localhost" 				'資料庫的IP ADDRESS
DBUser = "tqm2"						'資料庫的帳號
DBPassword = "0926666905"			'資料庫的密碼
DBName = "Barcode119"				'資料庫的名稱

DBConnSTR = "Provider=MSOLEDBSQL;" & _
			"Password="&DBPassword&";"& _
			"Persist Security Info=False;"& _
			"User ID="&DBUser&";" & _
			"Initial Catalog="&DBName&";"& _ 
			"Data Source="&DBSource

Set OBJconn = Server.CreateObject("ADODB.Connection")
OBJconn.Open DBConnSTR
Set rs = Server.CreateObject("ADODB.RecordSet")
%>