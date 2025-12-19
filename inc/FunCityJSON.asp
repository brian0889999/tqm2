<!--#include file="common.asp"-->
<!--#include file="JSON_2.0.4.asp"-->
<!--#include file="JSON_UTIL.asp"-->
<%
sqlstr = "select distinct(CityName) as citys from (select distinct(CaseFrom) as CityName from Case_Basic union all select distinct(CaseTo) as CityName from Case_Basic ) a where 1=1 "
If request("p")&"">"" Then
sqlstr = sqlstr & " and CityName like '"&request("p")&"%' "
end if
sqlstr = sqlstr & " order by 1"
response.write "{""jsondata"":"
QueryToJSON(Objconn, sqlstr ).Flush
response.write "}"
%>