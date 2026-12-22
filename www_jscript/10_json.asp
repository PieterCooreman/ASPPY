<%@ Language="JScript" %>
<%
var obj = { a: 1, b: [1, 2, { c: true }], d: "x\"y", e: null };
var r = [];
r.push(JSON.stringify(obj));
r.push(JSON.stringify({ a: 1 }, null, 2).replace(/\n/g, "~"));
var back = JSON.parse('{"n":1.5,"s":"t","b":false,"z":null,"arr":[1,2]}');
r.push(back.n + "," + back.s + "," + back.b + "," + (back.z === null) + "," + back.arr.length);
r.push(JSON.stringify({ x: undefined, y: 1 }));
r.push(JSON.stringify([undefined, 1]));
var cir = {};
cir.self = cir;
try { JSON.stringify(cir); r.push("no-throw"); } catch (e) { r.push(e instanceof TypeError); }
r.push(JSON.parse("[1,2,3]").length);
r.push(JSON.stringify("q\"uote"));
r.push(JSON.stringify(1e21));
r.push(JSON.parse('{"a":1}', function (k, v) { return typeof v === "number" ? v * 10 : v; }).a);
r.push(JSON.stringify({ k: new Date(0) }));
Response.Write(r.join("|"));
%>
