<!DOCTYPE html>
<html>
<head>
<title>案件繳款單列印</title>
<script src="js/JsBarcode.all.min.js"></script>
</head>
<!--#include file="inc/Common.asp"-->
<!--#include file="inc/Func.asp"-->
<!--#include file="inc/FunBarCode.asp"-->
<%
Set rs2 = Server.CreateObject("ADODB.RecordSet")

BankCaseNo = Request("BankCaseNo")


IF trim(BankCaseNo&"")=""  Then
		response.write "資料不完整，請重新查詢。"
		response.end
End IF

%>
<body leftmargin="0" rightmargin="0" style="font-family:標楷體;font-size:12px;">

<%

SQLSTR = " select * from Case_Basic where BankCaseNo='"&BankCaseNo&"' " & vbcrlf 

rs.Open sqlstr,Objconn,3,1
	If rs.recordcount > 0 Then
		UserName = rs("UserName")
		UserID = rs("UserID")
		UserAddress = rs("UserAddress")
		Address = rs("Address")
		CaseDate = rs("CaseDate")
		CaseTime = rs("CaseTime")
		BankPayLimitDate = rs("BankPayLimitDate")
		BankAccount = rs("BankAccount")
		BarCode1 = rs("BarCode1")
		BarCode2 = rs("BarCode2")
		BarCode3 = rs("BarCode3")
		BankCaseNo = rs("BankCaseNo")
		Reason = rs("Reason")
		If IsDate(CaseDate & " " & CaseTime) then
			CaseDateTime = cdate(CaseDate & " " & CaseTime)
			ShowCaseDate = Year(CaseDateTime) & "年 " & right("0"&Month(CaseDateTime),2) & " 月 " & right("0"&Day(CaseDateTime),2) & " 日 " & right("0"&Hour(CaseDateTime),2) & " 時 " & right("0"&Minute(CaseDateTime),2) & " 分 "
		end if
		
		If IsDate(BankPayLimitDate) then
			PayDate = CDATE(BankPayLimitDate)
			BankPayLimitDateStr = Year(PayDate) & "年 " & right("0"&Month(PayDate),2) & " 月 " & right("0"&Day(PayDate),2) & " 日 "
		end if
		
	End IF
rs.Close

%>
	<table width="780" align="center" border="0" cellpadding="0" cellspacing="0" style="margin-left:5px;font-size:15px;line-height:25px;">
    	<tr>
        	<td align="center" colspan="20">
            <div style="font-size:24px;">臺北市政府消防局救護車使用費繳款單</div>
            <br><br>
            </td>
        </tr>
        <tr>
        	<td align="left" width="50%">案件編號：<%=BankCaseNo%></td>
            <td align="right" width="50%">單號：<%=BankAccount%></td>
        </tr>
        <tr>
        	<td align="center" colspan="20">
            <table width="100%" cellpadding="0" cellspacing="0" style="border:1px solid #000000;font-size:15px;line-height:30px;">
            	<tr >
                	<td width="13%" style="border-right:1px solid #000000;border-bottom:1px solid #000000;" align="center">使用人</td>
                    <td width="37%" style="border-right:1px solid #000000;border-bottom:1px solid #000000;">&nbsp;<%=UserName%></td>
                    <td width="13%" style="border-right:1px solid #000000;border-bottom:1px solid #000000;" align="center">身分證號碼</td>
                    <td width="37%" style="border-bottom:1px solid #000000;">&nbsp;<%=UserID%></td>
                </tr>
            	<tr >
                	<td style="border-right:1px solid #000000;border-bottom:1px solid #000000;" align="center">地　址</td>
                    <td colspan="3" style="border-bottom:1px solid #000000;">&nbsp;<%=UserAddress%></td>
                </tr>
            	<tr >
                	<td style="border-right:1px solid #000000;border-bottom:1px solid #000000;" align="center">使用日期</td>
                    <td colspan="3" style="border-bottom:1px solid #000000;">&nbsp;<%=ShowCaseDate%></td>
                </tr>
            	<tr >
                	<td style="border-right:1px solid #000000;border-bottom:1px solid #000000;" align="center">使用地點</td>
                    <td colspan="3" style="border-bottom:1px solid #000000;">&nbsp;<%=Address%></td>
                </tr>
            	<tr >
                	<td style="border-right:1px solid #000000;border-bottom:1px solid #000000;" align="center">使用事實</td>
                    <td colspan="3" style="border-bottom:1px solid #000000;">&nbsp;<%=Reason%></td>
                </tr>
            	<tr >
                	<td style="border-right:1px solid #000000;border-bottom:1px solid #000000;" align="center">收費依據</td>
                    <td colspan="3" style="border-bottom:1px solid #000000;">&nbsp;緊急醫療救護法第20條、臺北市救護車設置機關(構)救護車收費基準及臺北市民眾濫用消防局
                    <br>&nbsp;救護車收費計畫</td>
                </tr>
            	<tr >
                	<td style="border-right:1px solid #000000;border-bottom:1px solid #000000;" align="center">繳款金額</td>
                    <td style="border-right:1px solid #000000;border-bottom:1px solid #000000;">&nbsp;新臺幣 1,800 元整</td>
                    <td style="border-right:1px solid #000000;border-bottom:1px solid #000000;" align="center">繳款期限</td>
                    <td style="border-bottom:1px solid #000000;">&nbsp;<%=BankPayLimitDateStr%></td>
                </tr>
                <tr>
                	<td colspan="3" rowspan="2" style="border-right:1px solid #000000;" >
                    <div style="line-height:20px;">
                        <div>繳款期限：收到繳款單次日起14日內。</div>
                        <div>說明:</div>
                        <div>一、請於繳款期限內至代收機構(全家、萊爾富及OK便利商店)、台北</div>
                        <div>　　富邦銀行各分行或使用ATM轉帳方式(跨行轉帳手續費由繳款人負</div>
                        <div>　　擔)繳納款項；逾期繳款者請至臺北市政府消防局緊急救護科繳</div>
                        <div>　　款，並依規費法第20條規定加徵滯納金與利息(詳細注意事項請</div>
                        <div>　　翻至背面)。</div>
                        <div>二、臺端如有不服，請依訴願法第4條、第14條及第58條規定，自本件</div>
                        <div>　　行政裁處書達到（或公告期滿）之次日起30日內，繕具訴願書向</div>
                        <div>　　本府法務局（臺北市信義區市府路1號）遞送（以實際收受訴願</div>
                        <div>　　書之日期為準，而非投郵日）。</div>

                        
      <!--                  <div>一、請於繳款期限內至下列機構完成繳納：</div>
                        <div>　(一)代收機構：</div>
                        <div>　　(1)便利超商（全家、萊爾富及OK）</div>
                        <div>　　(2)台北富邦銀行各分行</div>
                        <div>　　(3)自動化設備繳款（ATM、網路銀行）</div>
                        <div>　(二)臺北市政府消防局(臺北市信義區松仁路1號)</div>
                        <div>二、跨行轉帳手續費用由繳款人負擔。</div>
                        <div>三、逾期繳款者不可於代收機構繳納，並依規費法第20條規定加收滯納金及利息依法移送法務部行政執行署所屬行政執行處強制執行。</div>
                        <div>四、詳細繳款注意事項請翻至背面。</div>-->
                    </div>
                    </td>
                    <td align="center" style="border-bottom:1px solid #000000;">銀行收訖戳記</td>
                </tr>
                <tr>
                	<td style="line-height:200px;">&nbsp;</td>
                </tr>
            </table>
            <div style="text-align:center;font-size:12px;">繳款人收執聯</div>
            </td>
        </tr>
        
    	<tr>
        	<td align="center" colspan="20">
            <table width="100%" cellpadding="0" cellspacing="0">
            	<TR>
            	<td width="500" style="border-top:1px dotted #000000;">
                
                <table width="100%" cellpadding="0" cellspacing="0" style="margin-right:5px;font-size:15px;line-height:25px;">
                <tr>
                    <td align="center" colspan="20"><div style="font-size:18px;margin-bottom:10px;">臺北市政府消防局救護車使用費繳款單</div></td>
                </tr>
                <tr>
                    <td align="left" width="40%">案件編號：<%=BankCaseNo%></td>
                    <td align="right" width="60%">單號：<%=BankAccount%></td>
                </tr>
                </table>
                <table width="100%" cellpadding="0" cellspacing="0" style="margin-right:5px;border:1px solid #000000;font-size:15px;line-height:25px;">
                    <tr >
                        <td width="15%" style="border-right:1px solid #000000;border-bottom:1px solid #000000;" align="center">使用人</td>
                        <td width="33%" style="border-bottom:1px solid #000000;">&nbsp;<%=UserName%></td>
                        <td width="18%" style="border-bottom:1px solid #000000;" align="center">&nbsp;</td>
                        <td width="34%" style="border-bottom:1px solid #000000;">&nbsp;</td>
                    </tr>
                    <tr >
                        <td style="border-right:1px solid #000000;border-bottom:1px solid #000000;" align="center">使用日期</td>
                        <td colspan="3" style="border-bottom:1px solid #000000;">&nbsp;<%=ShowCaseDate%></td>
                    </tr>
                    <tr >
                        <td style="border-right:1px solid #000000;border-bottom:1px solid #000000;" align="center">使用事實</td>
                        <td colspan="3" style="border-bottom:1px solid #000000;">&nbsp;<%=Reason%></td>
                    </tr>
                    <tr >
                        <td style="border-right:1px solid #000000;border-bottom:1px solid #000000;" align="center">收費依據</td>
                        <td colspan="3" style="border-bottom:1px solid #000000;">&nbsp;緊急醫療救護法第20條、臺北市救護車設置機關(構)救護
                        <br>&nbsp;車收費基準及臺北市民眾濫用消防局救護車收費計畫</td>
                    </tr>
                    <tr >
                        <td style="border-right:1px solid #000000;border-bottom:1px solid #000000;" align="center">繳款金額</td>
                        <td style="border-bottom:1px solid #000000;">&nbsp;新臺幣 1,800 元整</td>
                        <td style="border-bottom:1px solid #000000;" align="center">&nbsp;</td>
                        <td style="border-bottom:1px solid #000000;">&nbsp;</td>
                    </tr>
                    <tr>
                        <td colspan="3" rowspan="2" style="border-right:1px solid #000000;" valign="top" >
                        <div style="line-height:20px;">
                            <div align="center">銀行交易代號：190210、190220</div>
                            <div align="center">委託單位代號：21343</div>
                            <!--
                            <div align="center"  style="font-family:'IDAutomationHC39M';font-size:16px;height:45px;">*<%=BankAccount%>*</div>
                            -->
                            <!--
                            <div align="center" style="margin-top:15px;"><%=fncode128(BankAccount)%><br><span style="font-family:'Courier New';font-size:11px;"><%=BankAccount%></span></div>                            
                            -->
                            <div align="center" style="margin-top:15px;"><svg class="barcode" jsbarcode-value="<%=BankAccount%>" jsbarcode-width="1" jsbarcode-height="60" jsbarcode-format="code128"    jsbarcode-textmargin="0" jsbarcode-fontoptions="bold"></svg></div>
                        </div>
                        </td>
                        <td align="center" style="border-bottom:1px solid #000000;">銀行收訖戳記</td>
                    </tr>
                    <tr>
                        <td style="line-height:100px;">&nbsp;</td>
                    </tr>
                </table>
                </td>
                <td style="border-top:1px dotted #000000;" valign="top">

                <table width="100%" cellpadding="0" cellspacing="0" style="margin:10px;font-size:15px;line-height:25px;">
                <tr>
                    <td align="center" colspan="20"><div style="font-size:18px;margin-bottom:10px;">超商條碼專區</div></td>
                </tr>
                <tr>
                    <td align="center" colspan="20">
                	<table width="250" cellpadding="0" cellspacing="0" style="font-size:15px;line-height:25px;border:1px solid #000000;">
                    <tr>
                    	<td align="center" valign="top">
                        <!--
                        <div style="margin-top:30px;font-family:'IDAutomationHC39M';font-size:12px;height:45px;">*<%=BarCode1%>*</div>
                        <div style="margin-top:30px;font-family:'IDAutomationHC39M';font-size:12px;height:45px;">*<%=BarCode2%>*</div>
                        <div style="margin-top:30px;font-family:'IDAutomationHC39M';font-size:12px;height:45px;">*<%=BarCode3%>*</div>
                        -->
                        <!--
                        <div style="margin-top:30px;"><%=fncode128(BarCode1)%><br><span style="font-family:'Courier New';font-size:11px;"><%=BarCode1%></span></div>
                        <div style="margin-top:30px;"><%=fncode128(BarCode2)%><br><span style="font-family:'Courier New';font-size:11px;"><%=BarCode2%></span></div>
                        <div style="margin-top:30px;"><%=fncode128(BarCode3)%><br><span style="font-family:'Courier New';font-size:11px;"><%=BarCode3%></span></div>
                        -->                       
                        <div style="margin-top:20px;"><svg class="barcode" jsbarcode-value="<%=BarCode1%>" jsbarcode-width="1" jsbarcode-height="60" jsbarcode-format="code128"    jsbarcode-textmargin="0" jsbarcode-fontoptions="bold"></svg></div>
                        <div style="margin-top:20px;"><svg class="barcode" jsbarcode-value="<%=BarCode2%>" jsbarcode-width="1" jsbarcode-height="60" jsbarcode-format="code128"    jsbarcode-textmargin="0" jsbarcode-fontoptions="bold"></svg></div>
                        <div style="margin-top:20px;"><svg class="barcode" jsbarcode-value="<%=BarCode3%>" jsbarcode-width="1" jsbarcode-height="60" jsbarcode-format="code128"    jsbarcode-textmargin="0" jsbarcode-fontoptions="bold"></svg></div>
                        <div style="margin-top:20px;">&nbsp;</div>
                        </td>
                    </tr>
                    </table>
                    </td>
                </tr>
                </table>
                
                </td>
                </tr>
            </table>
            <div style="text-align:center;font-size:12px;">台北富邦銀行或超商存查聯</div>
            
            </td>
        </tr>
        
        
        
        
        
        
        
	</table>

	<P style='page-break-after:always'>&nbsp;</P>
	<br>
	<table width="780" align="center" border="0" cellpadding="0" cellspacing="0" style="margin-left:5px;font-size:15px;line-height:25px;">
	<tr>
    	<td>
        <div style="text-align:center;font-size:26px;">臺北市政府消防局繳納救護車使用費注意事項</div>
        <br><br><br>
        <div>使用人繳費方式 :</div>
        <div style="margin-left:15px;">一、超商繳款：</div>
        <div style="margin-left:45px;">請攜帶繳款單至全省全家、萊爾富及OK便利超商繳費。</div>
        <div style="margin-left:15px;">二、臨櫃繳納</div>
        <div style="margin-left:45px;">請攜帶繳款單至台北富邦銀行櫃檯繳款。</div>
        <div style="margin-left:15px;">三、自動櫃員機(ATM)轉帳繳款</div>
        <div style="margin-left:45px;">您可利用各地貼有自動化服務跨行轉帳之櫃員機進行繳款，如為跨行交易轉帳手續費將自動由您的帳戶扣除，繳款流程如下：</div>
        <div style="margin-left:45px;">(1）選擇「轉帳」功能服務。</div>
        <div style="margin-left:45px;">(2）轉入「銀行代號」（台北富邦）：012。</div>
        <div style="margin-left:45px;">(3）「輸入轉帳帳號」:請輸入繳款單右上方16碼編碼。</div>
        <div style="margin-left:45px;">(4）輸入繳款金額。</div>
        <div style="margin-left:45px;">(5）確認轉帳，取回交易明細表並妥善保存。</div>
        <div style="margin-left:15px;">四、網路銀行繳款</div>
        <div style="margin-left:45px;">(1）<div style="margin-left:30px;margin-top: -1.58rem;">請先與往來金融機構(郵局、銀行、信用合作社、農會等)申請網路銀行，即可透過該金融機構網路銀行進行轉帳繳款，如為跨行交易轉帳手續費將自動由您的帳戶扣除。</div></div>
        <div style="margin-left:45px;">(2）<div style="margin-left:30px;margin-top: -1.58rem;">轉帳繳款畫面各金融機構網路銀行設計不同互有差異，請於要求「輸入轉帳帳號」時，輸入「繳款單右上方16碼編碼」。</div></div>
        <div style="margin-left:15px;">五、攜帶繳款單至臺北市政府消防局逕行繳款。</div>
        <div style="margin-left:15px;">六、<div style="margin-left: 30px;margin-top: -1.58rem;">逾期繳款者不可於代收機構繳納，並依規費法第20條規定加收滯納金及利息依法移送法務部行政執行署所屬行政執行處強制執行。</div></div>
        <div style="margin-left:45px;"><b>註：規費法第20條規定：「各機關對逾期繳納規費者，除法律另有規定外，每逾二日 
按滯納數額加徵百分之一滯納金；逾三十日仍未繳納者，移送強制執行。 

前項應納規費，應自滯納期限屆滿之次日起，至繳費義務人繳納之日止，依第十六條第 
三項規定之存款利率，按日加計利息，一併徵收」</b></div>
        <div style="margin-left:15px;">七、如您有任何問題，歡迎逕洽本局緊急救護科，02-2729-7668#6411、6415及6422。</div>
        </td>
    </tr>
	</table>


</Body>
<!--#include file="inc/Close_Connection.asp"-->
<script>
JsBarcode(".barcode").init();
window.print();
</script>
</html>