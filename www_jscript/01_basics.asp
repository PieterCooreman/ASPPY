<%@ Language="JScript" %>
<%
var out = [];
out.push(1 + 2 * 3);
out.push(10 / 4);
out.push(7 % 3);
out.push(-7 % 3);
out.push("a" + 1 + 2);
out.push(1 + 2 + "a");
out.push(0.1 + 0.2);
out.push(1e21);
out.push(-0);
out.push(1 / 0);
out.push(-1 / 0);
out.push(0 / 0);
out.push((16).toString(2));
out.push(1e-7);
var s = "a\tb\nc";
out.push(s.length);
out.push("\u0445\u0430\u0432\u0430\u0441\u043A\u0430\u0440".length);
Response.Write(out.join("|"));
%>
