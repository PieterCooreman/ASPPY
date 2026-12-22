<%@ Language="JScript" %>
<html><body>
<p>Literal "text" &amp; &#1040;&#1041; stays as-is.</p>
<%
var name = "World";
var items = ["a", "b"];
%>
<h1>Hello <%= name %></h1>
<ul>
<% for (var i = 0; i < items.length; i++) { %>
  <li><%= items[i].toUpperCase() %></li>
<% } %>
</ul>
<p><%= 1 + 2 %></p>
</body></html>
