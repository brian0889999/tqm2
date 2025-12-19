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

'CSVDBConnSTR = "Provider=MSDASQL;Driver={Microsoft Text Driver (*.txt; *.csv)};DBQ=" & Server.MapPath("upload") &"\"& Request("filename")
CSVDBConnSTR = "Driver={Microsoft Text Driver (*.txt; *.csv)};DBQ=" & Server.MapPath("upload")


response.write CSVDBConnSTR

Set CSVObjconn = Server.CreateObject("ADODB.Connection")
CSVObjconn.Open CSVDBConnSTR
'Set rs2= Server.CreateObject("ADODB.RecordSet")

%>