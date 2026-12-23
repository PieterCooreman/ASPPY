<%@ Language="VBScript" %>
<%
Function VbGreet(who)
  VbGreet = "hello " & who
End Function
Function VbSum(a, b)
  VbSum = a + b
End Function
%>
<%
Response.Write JsUpper("mixed")
Response.Write "|"
Response.Write VbSum(JsHalf(10), 1)
Response.Write "|"
Response.Write JsGreet("js")
Response.Write "|"
Response.Write Repeat("ab", 2)
%>
<script runat="server" language="JScript">
function JsUpper(s) { return String(s).toUpperCase(); }
function JsHalf(n) { return n / 2; }
function JsGreet(who) { return VbGreet(who).toUpperCase(); }
</script>
<script runat="server" language="VBScript">
Function Repeat(s, n)
  Repeat = String(n, "")
  Repeat = s & s
End Function
</script>
