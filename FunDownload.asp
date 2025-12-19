<!--#include file="inc/Common.asp"-->
<!--#include file="inc/Func.asp"-->
<%
url = request("fileurl")
filename = request("filename")

'response.write url
'response.write filename
'response.end
call downloadfile(url,filename)
%>
<!--#include file="inc/Close_Connection.asp"-->