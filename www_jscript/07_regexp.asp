<%@ Language="JScript" %>
<%
var re = /(\d+)-(\d+)/g;
var r = [];
var m = re.exec("12-34 56-78");
r.push(m[0] + "/" + m[1] + "/" + m[2] + "/" + m.index);
m = re.exec("12-34 56-78");
r.push(m[1]);
r.push(re.lastIndex);
r.push(re.exec("12-34 56-78"));
var t = /a/i;
r.push(t.test("A") + "," + t.global + "," + t.ignoreCase);
var c = new RegExp("^ab+$");
r.push(c.test("abbb"));
r.push("2026-12-23".match(/\d+/g).join("/"));
r.push("aaa".match(/b/));
r.push(/x/.source);
var dyn = new RegExp("\\d{2}", "g");
r.push(dyn.test("ab12"));
r.push("CaseSensitive".replace(/case/i, ""));
var greedy = "a1b2".match(/a.*b/)[0];
r.push(greedy);
r.push("a1b2".match(/a.*?b/)[0]);
Response.Write(r.join("|"));
%>
