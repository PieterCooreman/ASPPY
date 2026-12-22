<%@ Language="JScript" %>
<%
function Point(x, y) { this.x = x; this.y = y; }
Point.prototype.norm = function () { return Math.sqrt(this.x * this.x + this.y * this.y); };
var p = new Point(3, 4);
var o = { a: 1, "b c": 2, 3: 4 };
var r = [];
r.push(p.norm());
r.push(p instanceof Point);
r.push("a" in o);
r.push(o.hasOwnProperty("a"));
r.push(delete o.a);
r.push("a" in o);
r.push(o["b c"]);
r.push(o[3]);
var q = {};
for (var kk in Point.prototype) q[kk] = 1;
r.push("norm" in q);
r.push(o.toString());
r.push(Object.keys({ x: 1, y: 2 }).join(","));
var proto = { greet: function () { return "hi"; } };
var child = Object.create(proto);
r.push(child.greet());
r.push(typeof Point);
Response.Write(r.join("|"));
%>
