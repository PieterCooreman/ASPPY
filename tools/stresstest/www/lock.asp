<%@LANGUAGE="VBSCRIPT"%><%
' Session en Application.Lock: elke request schrijft in de sessie en in een gedeelde teller.
Session("n") = Session("n") + 1
Application.Lock
Application("hits") = Application("hits") + 1
Application.Unlock
Response.Write "lock " & Session("n") & " " & Application("hits")
%>
