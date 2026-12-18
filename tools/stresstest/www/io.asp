<%@LANGUAGE="VBSCRIPT"%><%
' Pagina die wacht op een trage backend: ?ms=wachttijd, ?bp=poort van de backend.
Dim ms, bp, x : ms = 100 : bp = 8195
If Request.QueryString("ms") <> "" Then ms = CLng(Request.QueryString("ms"))
If Request.QueryString("bp") <> "" Then bp = CLng(Request.QueryString("bp"))
Set x = Server.CreateObject("MSXML2.ServerXMLHTTP")
x.open "GET", "http://127.0.0.1:" & bp & "/slow?ms=" & ms, False
x.send
Response.Write "io " & x.status & " " & x.responseText
%>
