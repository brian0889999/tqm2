<%
'logout
IF Request("logout")="True" Then
	session.contents.removeall   
  	session.abandon
	response.redirect "Default.asp"   
End IF


IF Session("UID")&""="" Then
	%>
	<script>
	alert("網頁逾時，請重新登入!!");
	window.location = "Default.asp";
	</script>
	<%
	response.end
ENd IF

'Default PageClass
MainPage = "MainPage"
leftFlag = True

'PageClass
Session("Page")=Request("p")
SELECT CASE Request("p")
	CASE "Case_Main"
		Session("Area")="CASE"
		MainPage = Request("p")
	CASE "SYSTEM"
		Session("Area")="SYSTEM"
		MainPage = Request("p")
	CASE ELSE
		MainPage = Request("p")
END SELECT

%>