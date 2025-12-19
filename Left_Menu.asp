<!--#include File="inc/Common.asp"-->
<!--#include File="inc/Func.asp"-->
<link rel="StyleSheet" href="Style/dtree.css" type="text/css">
<script type="text/javascript" src="js/dtree.js"></script>
<script type="text/javascript">

a = new dTree('a');
a.config.useCookies=false;

a.add(0,-1,'首頁','index.asp');
a.add(1,0,'派工案件','index.asp?tid=1');
a.add(2,1,'案件建立','index.asp?tid=1&p=Case_Add');
document.write(a);
</Script>
<Script>
//a.openAll(); //打開全部的TREE
//a.closeAll(); //全部關起來
<%
'若為子項目，則自動開啟該node
IF Request("tid")<>"" Then
	response.write "a.openTo("&Request("tid")&",true);"
End IF
%>
//a.openTo(11,true); //開啟該node 11
</Script>




