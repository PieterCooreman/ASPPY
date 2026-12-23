<%@ Language="JScript" %>
<%
var d = new Date(Date.UTC(2026, 11, 23, 10, 30, 45));
var r = [];
r.push(d.getUTCFullYear());
r.push(d.getUTCMonth());
r.push(d.getUTCDate());
r.push(d.getUTCHours());
r.push(d.getUTCMinutes());
r.push(d.toUTCString());
r.push(d.toISOString());
r.push(d.toISOString().length);
r.push(new Date(0).toISOString());
var d2 = new Date(2026, 0, 31);
d2.setMonth(d2.getMonth() + 1);
r.push(d2.getMonth() + "/" + d2.getDate());
var diff = new Date(2026, 0, 2) - new Date(2026, 0, 1);
r.push(diff / 86400000);
r.push(Date.parse("2026-12-23T00:00:00Z"));
r.push(new Date(0).getTime());
r.push(new Date(2026, 11, 23).getFullYear());
r.push(typeof Date.now());
r.push(JSON.stringify(new Date(Date.UTC(2026, 0, 2))));
r.push(new Date(NaN).toString());
r.push(new Date(86400000 * 3).getUTCDate());
Response.Write(r.join("|"));
%>
