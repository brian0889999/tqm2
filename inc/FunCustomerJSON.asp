<!--#include file="common.asp"-->
<!--#include file="JSON_2.0.4.asp"-->
<!--#include file="JSON_UTIL.asp"-->
<%
sqlstr = "select custnm as custname,custid from customer where 1=1 "
If request("p")&"">"" Then
sqlstr = sqlstr & " and custnm like '"&request("p")&"%' "
end if
sqlstr = sqlstr & " order by 1"
response.write "{""jsondata"":"
QueryToJSON(Objconn, sqlstr ).Flush
response.write "}"
%>