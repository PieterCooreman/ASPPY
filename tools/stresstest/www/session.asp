<%@LANGUAGE="VBSCRIPT"%><%
' Zet ?kb=grootte aan data in de sessie. Zonder cookies maakt elke request een nieuwe sessie:
' zo zie je hoe het geheugen groeit.
Dim kb : kb = 10
If Request.QueryString("kb") <> "" Then kb = CLng(Request.QueryString("kb"))
Session("blob") = String(kb * 1024, "x")
Response.Write "session " & Session.SessionID & " " & Len(Session("blob"))
%>
