<!--#include file="inc/Common.asp"-->
<!--#include file="inc/Func.asp"-->
<style type="text/css">
<!--
@import url("style/DIS.css");
-->
</style>

<%
Response.Charset="BIG5"
set rs2 = Server.CreateObject("ADODB.RecordSet")
set rs3 = Server.CreateObject("ADODB.RecordSet")




%>
<Table width="100%" align="center" cellpadding="0" cellspacing="0">
<TR>
	<TD height="20"></TD>
</TR>
<TR>
	<TD>
        
    
	</TD>
</TR>
<TR>
	<TD height="15"></TD>
</TR>
</Table>

<script>

function SearchGo(){
	CustOrderNo = document.getElementById("CustOrderNoId").value ;
	DyeNo = document.getElementById("DyeNoId").value ;
	if(CustOrderNo==""&&DyeNo==""){
		alert("請至少輸入一項查詢條件。");
		return false;
	}else
	{
		OpenWinXYnew('WIN_Navigation.asp?CustOrderNo='+escape(CustOrderNo)+'&dyeno='+escape(DyeNo),'NaviWin','','resizable=yes,scrollbars=yes,width=550,height=300',-200,0);
	}
}

</script>



<!--#include file="inc/Close_Connection.asp"-->
