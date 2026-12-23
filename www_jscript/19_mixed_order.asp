<%@ Language="VBScript" %>
<% ' The JScript block below runs first: another language runs first in IIS. %>
<% Response.Write "inline:" & jv & "|" %>
<%
Dim shared
Set shared = JsShared()
Response.Write shared.n & "|" & shared.twice(4) & "|" & JsList().length & "|"
%>
<script runat="server" language="JScript">
var jv = 11;
function JsShared() { return {n: 5, twice: function (x) { return x * 2; }}; }
function JsList() { return [1, 2]; }
Response.Write("js:" + true + "|" + JsList() + "|");
</script>
