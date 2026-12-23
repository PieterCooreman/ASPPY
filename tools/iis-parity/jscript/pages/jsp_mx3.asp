<%@ LANGUAGE="JScript" %>
<!--#include file="jsp_inc.inc"-->
<script runat="server" language="JScript" src="jsp_lib.js"></script>
<ul>
<% for (var i = 0; i < 2; i++) { %>
  <li><%= i %></li>
<% } %>
</ul>
<% if (true) { %>yes<% } else { %>no<% } %>
<%= inc(1) %>|<%= lib(1) %>|<%= null %>|<%= undefined %>|<%= [1,2] %>|<%= 1.50 %>|<%= true %>|<%= new Date(2020,0,31) %>
<%
try { Response.Write("t1;"); Response.End(); } catch (e) { Response.Write("caught;"); } finally { Response.Write("fin;"); }
Response.Write("after");
%>
