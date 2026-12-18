<%@LANGUAGE="VBSCRIPT"%><%
' Rekenzware pagina: ?n=aantal lusdoorgangen (standaard 20000, ongeveer 200 ms).
Dim n, i, s, t : n = 20000 : s = 0 : t = ""
If Request.QueryString("n") <> "" Then n = CLng(Request.QueryString("n"))
For i = 1 To n
  s = s + (i Mod 7) * 3
  If i Mod 1000 = 0 Then t = t & CStr(s) & ","
Next
Response.Write "cpu " & s & " " & Len(t)
%>
