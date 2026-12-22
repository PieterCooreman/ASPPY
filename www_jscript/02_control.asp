<%@ Language="JScript" %>
<%
var r = [];
for (var i = 0; i < 3; i++) r.push(i);
var j = 0;
while (j < 3) { j++; if (j == 2) continue; r.push("w" + j); }
var k = 0;
do { k++; } while (k < 5);
r.push("k" + k);
var o = { a: 1, b: 2 };
var keys = [];
for (var p in o) keys.push(p);
keys.sort();
r.push(keys.join(","));
var vals = [];
for each (var v in [10, 20]) vals.push(v);
r.push(vals.join("+"));
outer:
for (var x = 0; x < 3; x++) {
  for (var y = 0; y < 3; y++) {
    if (y == 1) continue outer;
    if (x == 2) break outer;
    r.push(x + ":" + y);
  }
}
switch (2) {
  case 1: r.push("one"); break;
  case 2: r.push("two");
  default: r.push("def");
}
r.push(typeof undefinedVar);
r.push([1,2,3].length && "and");
Response.Write(r.join("|"));
%>
