<!--#include file="inc/Common.asp"-->
<!--#include file="inc/Func.asp"-->
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head>
<meta http-equiv="Content-Type" content="text/html; charset=big5" />
<title>案件資料匯入</title>
<style type="text/css">
<!--
@import url("style/DIS.css");
-->
</style>
</head>
<body>
<br>
<table width="968" border="0" align="center" cellpadding="2" cellspacing="2">
		<TR>
			<TD height="25">

<table align="center" width="100%" cellpadding="1" cellspacing="1" border="1" class="bodyText">
  <form name="theForm" action="FunDoUpload.asp"  method="post" enctype="multipart/form-data">
    <tr bgcolor="#CCFFFF">
      <td colspan="8" align="center" height="25"><b>案件資料匯入</b></td>
    </tr>
    <tr>
      <td width="188" align="right"><span class="FormTitle">下載匯入範本：</span></td>
      <td width="759" >&nbsp;<A href="Fundownload.asp?fileurl=<%=Server.URLEncode("uploadtemplate/case_sample.csv")%>&filename=<%=Server.URLEncode("救護資料匯入範例.CSV")%>" title="下載範本"><font class="cool">點我下載</font></a>
      </td>
    </tr>
    <tr>
      <td width="188" align="right"><span class="FormTitle">上傳匯入檔案：</span></td>
      <td width="759" ><Input type="file" name="uploadxls" size="40" class="FormText">
      </td>
    </tr>
    <tr >
      <td colspan="8" align="center"><input name="submit" type="submit" value="開始匯入" /></td>
	</tr>

    <Input type="hidden" name="actionurl" value="Case_History_Import_Do">
  </form>
</table>

			</TD>
		</TR>
</Table>


</body>
</html>
<!--#include file="inc/Close_Connection.asp"-->
