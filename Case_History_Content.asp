<%Response.Charset="BIG5"%><head>
<meta http-equiv="Content-Type" content="text/html; charset=big5" />
<title>歷史救護資料</title>
</head>
<!--#include file="inc/Common.asp"-->
<!--#include file="inc/Func.asp"-->

<style type="text/css">
<!--
@import url("style/DIS.css");
-->

.titleDiv {
	display:inline;
	border-bottom:1px solid #333333;
	margin-left:5px;
	margin-bottom:5px;
}

.detDiv {
	display:inline;
	margin-left:5px;
	margin-bottom:2px;
}



</style>


<%

SQLSTR = "SELECT UNIQID,text1 from case_history where text12>'' and text12='"&requesT("PATIENT_ID")&"' order by text4 desc"
rs.open sqlstr,Objconn,3,1
	If rs.recordcount > 0 Then
		rs.MoveFirst
		MyArray = rs.GetRows()
	ELSE
		response.write "此病患無相關救護資料!!"	
		response.end
	end if
rs.close



SQLSTR = "SELECT * FROM Case_History WHERE UNIQID='"&RequesT("UNIQID")&"'"
rs.Open SQLSTR,Objconn,3,1
IF rs.recordcount > 0 Then
	text1 = rs("text1")&"&nbsp;"	
	text2 = rs("text2")&"&nbsp;"	
	text3 = rs("text3")&"&nbsp;"	
	text4 = rs("text4")&"&nbsp;"	
	text5 = rs("text5")&"&nbsp;"	
	text6 = rs("text6")&"&nbsp;"	
	text7 = rs("text7")&"&nbsp;"	
	text8 = rs("text8")&"&nbsp;"	
	text9 = rs("text9")&"&nbsp;"	
	text10 = rs("text10")&"&nbsp;"	
	text11 = rs("text11")&"&nbsp;"	
	text12 = rs("text12")&"&nbsp;"	
	text13 = rs("text13")&"&nbsp;"	
	text14 = rs("text14")&"&nbsp;"	
	text15 = rs("text15")&"&nbsp;"	
	text16 = rs("text16")&"&nbsp;"	
	text17 = rs("text17")&"&nbsp;"	
	text18 = rs("text18")&"&nbsp;"	
	text19 = rs("text19")&"&nbsp;"	
	text20 = rs("text20")&"&nbsp;"	
	text21 = rs("text21")&"&nbsp;"	
	text22 = rs("text22")&"&nbsp;"	
	text23 = rs("text23")&"&nbsp;"	
	text24 = rs("text24")&"&nbsp;"	
	text25 = rs("text25")&"&nbsp;"	
	text26 = rs("text26")&"&nbsp;"	
	text27 = rs("text27")&"&nbsp;"	
	text28 = rs("text28")&"&nbsp;"	
	text29 = rs("text29")&"&nbsp;"	
	text30 = rs("text30")&"&nbsp;"	
	text31 = rs("text31")&"&nbsp;"	
	text32 = rs("text32")&"&nbsp;"	
	text33 = rs("text33")&"&nbsp;"	
	text34 = rs("text34")&"&nbsp;"	
	text35 = rs("text35")&"&nbsp;"	
	text36 = rs("text36")&"&nbsp;"	
	text37 = rs("text37")&"&nbsp;"	
	text38 = rs("text38")&"&nbsp;"	
	text39 = rs("text39")&"&nbsp;"	
	text40 = rs("text40")&"&nbsp;"	
	text41 = rs("text41")&"&nbsp;"	
	text42 = rs("text42")&"&nbsp;"	
	text43 = rs("text43")&"&nbsp;"	
	text44 = rs("text44")&"&nbsp;"	
	text45 = rs("text45")&"&nbsp;"	
	text46 = rs("text46")&"&nbsp;"	
	text47 = rs("text47")&"&nbsp;"	
	text48 = rs("text48")&"&nbsp;"	
	text49 = rs("text49")&"&nbsp;"	
	text50 = rs("text50")&"&nbsp;"	
	text51 = rs("text51")&"&nbsp;"	
	text52 = rs("text52")&"&nbsp;"	
	text53 = rs("text53")&"&nbsp;"	
	text54 = rs("text54")&"&nbsp;"	
	text55 = rs("text55")&"&nbsp;"	
	text56 = rs("text56")&"&nbsp;"	
	text57 = rs("text57")&"&nbsp;"	
	text58 = rs("text58")&"&nbsp;"	
	text59 = rs("text59")&"&nbsp;"	
	text60 = rs("text60")&"&nbsp;"	
	text61 = rs("text61")&"&nbsp;"	
	text62 = rs("text62")&"&nbsp;"	
	text63 = rs("text63")&"&nbsp;"	
	text64 = rs("text64")&"&nbsp;"	
	text65 = rs("text65")&"&nbsp;"	
	text66 = rs("text66")&"&nbsp;"	
	text67 = rs("text67")&"&nbsp;"	
	text68 = rs("text68")&"&nbsp;"	
	text69 = rs("text69")&"&nbsp;"	
	text70 = rs("text70")&"&nbsp;"	
	text71 = rs("text71")&"&nbsp;"	
	showContent = true
ELSE
	showContent = false
End IF
rs.Close

set rs2 = Server.CreateObject("ADODB.RecordSet")
set rs3 = Server.CreateObject("ADODB.RecordSet")




%>

<script>
function clickgo(uniqid){
	document.getElementById("UNIQID").value=uniqid;
	document.theForm.submit();
}
</script>

<Table width="100%" align="center" cellpadding="0" cellspacing="0">
<TR>
	<TD height="20">
    <table width="885" border="0" align="center">
    	<tr>
        	<td>
                <form action="Case_History_Content.asp" method="post" name="theForm">
                	<Input type="hidden" name="PATIENT_ID" value="<%=Request("PATIENT_ID")%>">
                    <Input type="hidden" name="UNIQID" id="UNIQID" value="<%=requesT("UNIQID")%>">
            	<%
				for rows=0 to Ubound(MyArray,2)
					%>
					<Input type="button" value="<%=MyArray(1,rows)%>" class="FormText" style="margin:5px;" onclick="clickgo(<%=MyArray(0,rows)%>);">
					<%
				Next
				%>
                </form>
            </td>
        </tr>
    </table>
    </TD>
</TR>
<%IF showContent Then%>
<TR>
	<TD>
	<Table align="center" width="885" cellpadding="2" cellspacing="2" border="1">	
		<TR>
			<TD colspan="2" align="center" bgcolor="#FFFFCC" ><span class="pageName"><B>救護表</B></span></TD>
		</TR>
		<TR>
			<TD width="128" align="right"><span class="FormTitle">案號：</span></TD>
		  <TD width="737" align="left"><div style="display:inline;width:350px;"><%=text1%></div>
          <div style="display:inline;margin-left:20px;text-align:right;width:100px;" class="FormTitle">出勤單位：</div><%=text2%>
          </TD>
		</TR>
		<TR>
		  <TD width="128" align="right"><span class="FormTitle">車輛呼號：</span></TD>
		  <TD width="737" align="left"><div style="display:inline;width:350px;"><%=text3%></div>
          <div style="display:inline;margin-left:20px;text-align:right;width:100px;" class="FormTitle">接報時間：</div><%=text4%>
          </TD>
		</TR>
		<TR>
			<TD width="128" align="right"><span class="FormTitle">出勤通知時間：</span></TD>
		  <TD width="737" align="left"><div style="display:inline;width:350px;"><%=text5%></div>
          <div style="display:inline;margin-left:20px;text-align:right;width:100px;" class="FormTitle">到達現場時間：</div><%=text6%>
          </TD>
		</TR>
		<TR>
			<TD width="128" align="right"><span class="FormTitle">離開現場時間：</span></TD>
		  <TD width="737" align="left"><div style="display:inline;width:350px;"><%=text7%></div>
          <div style="display:inline;margin-left:20px;text-align:right;width:100px;" class="FormTitle">送達醫院時間：</div><%=text8%>
          </TD>
		</TR>
        
		<TR>
			<TD width="128" align="right"><span class="FormTitle">送達醫院：</span></TD>
		  <TD width="737" align="left"><div style="display:inline;width:350px;"><%=text9%></div>
          <div style="display:inline;margin-left:20px;text-align:right;width:100px;" class="FormTitle">送達醫院原因：</div><%=text10%>
          </TD>
		</TR>
		<TR>
			<TD width="128" align="right"><span class="FormTitle">患者姓名：</span></TD>
		  <TD width="737" align="left"><div style="display:inline;width:350px;"><%=text11%></div>
          <div style="display:inline;margin-left:20px;text-align:right;width:100px;" class="FormTitle">患者身份證字號：</div><%=text12%>
          </TD>
		</TR>
		<TR>
			<TD width="128" align="right"><span class="FormTitle">患者年齡：</span></TD>
		  <TD width="737" align="left"><div style="display:inline;width:350px;"><%=text13%></div>
          <div style="display:inline;margin-left:20px;text-align:right;width:100px;" class="FormTitle">患者性別：</div><%=text14%>
          </TD>
		</TR>
		<TR>
			<TD width="128" align="right"><span class="FormTitle">患者住址：</span></TD>
		  <TD width="737" align="left"><div style="display:inline;width:450px;"><%=text15%></div>
          </TD>
		</TR>
		<TR>
			<TD width="128" align="right"><span class="FormTitle">求救原因：</span></TD>
		  <TD width="737" align="left"><div style="display:inline;width:350px;"><%=text16%></div>
          <div style="display:inline;margin-left:20px;text-align:right;width:100px;" class="FormTitle">病患主訴：</div><%=text17%>
          </TD>
		</TR>
		<TR>
			<TD width="128" align="right"><span class="FormTitle">過去病史：</span></TD>
		  <TD width="737" align="left"><div style="display:inline;width:450px;"><%=text18%></div>
          </TD>
		</TR>
		<TR>
			<TD width="128" align="right"><span class="FormTitle">過敏史：</span></TD>
		  <TD width="737" align="left"><div style="display:inline;width:350px;"><%=text19%></div>
          <div style="display:inline;margin-left:20px;text-align:right;width:100px;" class="FormTitle">急救處置項目：</div><%=text20%>
          </TD>
		</TR>
  
		<TR>
			<TD colspan="2" align="center" bgcolor="#FFFFCC" ><span class="pageName"><B>生命徵象</B></span></TD>
		</TR>
		<TR>
		  <TD align="left" valign="top" colspan="2">
				<Table width="880" border="1" cellpadding="1" cellspacing="1">
                <TR>
                  <TD width="40" align="center"><b>時間</b></TD>
                  <TD width="100" align="center" ><b>測量點</b></TD>
                  <TD width="80" align="center" ><b>意識狀態</b></TD>
                  <TD width="40" align="center" ><b>呼吸</b></TD>
                  <TD width="40" align="center" ><b>脈搏</b></TD>
                  <TD width="40" align="center" ><b>血壓<br>收縮</b></TD>
                  <TD width="40" align="center" ><b>血壓<br>舒張</b></TD>
                  <TD width="40" align="center" ><b>血壓<br>其他</b></TD>
                  <TD width="40" align="center" ><b>SpO2</b></TD>
                  <TD width="40" align="center" ><b>血糖<br>值</b></TD>
                  <TD width="45" align="center" ><b>GCS(E)</b></TD>
                  <TD width="45" align="center" ><b>GCS(M)</b></TD>
                  <TD width="45" align="center" ><b>GCS(V)</b></TD>
                  <TD width="150" align="center" ><b>備註</b></TD>
                </TR>
                <TR>
                  <TD align="center"><%=text21%></TD>
                  <TD align="center"><%=text22%></TD>
                  <TD align="center"><%=text23%></TD>
                  <TD align="center"><%=text24%></TD>
                  <TD align="center"><%=text25%></TD>
                  <TD align="center"><%=text26%></TD>
                  <TD align="center"><%=text27%></TD>
                  <TD align="center"><%=text28%></TD>
                  <TD align="center"><%=text29%></TD>
                  <TD align="center"><%=text30%></TD>
                  <TD align="center"><%=text31%></TD>
                  <TD align="center"><%=text32%></TD>
                  <TD align="center"><%=text33%></TD>
                  <TD align="center"><%=text34%></TD>
                </TR>
                <TR>
                  <TD align="center"><%=text35%></TD>
                  <TD align="center"><%=text36%></TD>
                  <TD align="center"><%=text37%></TD>
                  <TD align="center"><%=text38%></TD>
                  <TD align="center"><%=text39%></TD>
                  <TD align="center"><%=text40%></TD>
                  <TD align="center"><%=text41%></TD>
                  <TD align="center"><%=text42%></TD>
                  <TD align="center"><%=text43%></TD>
                  <TD align="center"><%=text44%></TD>
                  <TD align="center"><%=text45%></TD>
                  <TD align="center"><%=text46%></TD>
                  <TD align="center"><%=text47%></TD>
                  <TD align="center"><%=text48%></TD>
                </TR>
                <TR>
                  <TD align="center"><%=text49%></TD>
                  <TD align="center"><%=text50%></TD>
                  <TD align="center"><%=text51%></TD>
                  <TD align="center"><%=text52%></TD>
                  <TD align="center"><%=text53%></TD>
                  <TD align="center"><%=text54%></TD>
                  <TD align="center"><%=text55%></TD>
                  <TD align="center"><%=text56%></TD>
                  <TD align="center"><%=text57%></TD>
                  <TD align="center"><%=text58%></TD>
                  <TD align="center"><%=text59%></TD>
                  <TD align="center"><%=text60%></TD>
                  <TD align="center"><%=text61%></TD>
                  <TD align="center"><%=text62%></TD>
                </TR>
				</Table>
          </TD>
		</TR>
		<TR>
			<TD width="128" align="right"><span class="FormTitle">實際救護地點：</span></TD>
		  <TD width="737" align="left"><div style="display:inline;width:350px;"><%=text63%></div>
          <div style="display:inline;margin-left:20px;text-align:right;width:100px;" class="FormTitle">檢傷分級：</div><%=text64%>
          </TD>
		</TR>
		<TR>
			<TD width="128" align="right"><span class="FormTitle">場所類型：</span></TD>
		  <TD width="737" align="left"><div style="display:inline;width:350px;"><%=text65%></div>
          <div style="display:inline;margin-left:20px;text-align:right;width:100px;" class="FormTitle">受傷部位：</div><%=text66%>
          </TD>
		</TR>
		<TR>
			<TD width="128" align="right"><span class="FormTitle">危急個案：</span></TD>
		  <TD width="737" align="left"><div style="display:inline;width:350px;"><%=text67%></div>
          <div style="display:inline;margin-left:20px;text-align:right;width:100px;" class="FormTitle">有無目擊：</div><%=text68%>
          </TD>
		</TR>
		<TR>
			<TD width="128" align="right"><span class="FormTitle">CPR：</span></TD>
		  <TD width="737" align="left"><div style="display:inline;width:350px;"><%=text69%></div>
          <div style="display:inline;margin-left:20px;text-align:right;width:100px;" class="FormTitle">ROSC：</div><%=text70%>
          </TD>
		</TR>
		<TR>
			<TD width="128" align="right"><span class="FormTitle">備註：</span></TD>
		  	<TD width="737" align="left"><%=text71%>
          </TD>
		</TR>
	</Table>
	</TD>
</TR>

<%END IF%>

<TR>
	<TD height="15"></TD>
</TR>
</Table>

<!--#include file="inc/Close_Connection.asp"-->
