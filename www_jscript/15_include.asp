<%@ Language="JScript" %>
<!--#include file="inc/helpers.inc"-->
<%
var r = [];
r.push(IncDouble(21));
r.push(IncTag());
r.push(LibTriple(3));
r.push(LibName);
Response.Write(r.join("|"));
%>
<script runat="server" language="JScript" src="inc/lib.js"></script>
