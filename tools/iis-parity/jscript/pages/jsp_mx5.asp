<%@ LANGUAGE="JScript" %>
<%
Response.Write("start;");
function d(n){return n==0?0:1+d(n-1)}
Response.Write(d(500)+";");
Response.Write(d(2000)+";");
var x = nosuch + 1;
%>
