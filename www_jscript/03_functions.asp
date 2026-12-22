<%@ Language="JScript" %>
<%
function add(a, b) { return a + b; }
var mul = function (a, b) { return a * b; };
function fact(n) { return n <= 1 ? 1 : n * fact(n - 1); }
function counter() { var n = 0; return function () { return ++n; }; }
var c = counter();
c(); c();
function sum() { var t = 0; for (var i = 0; i < arguments.length; i++) t += arguments[i]; return t; }
var o = { base: 10, add: function (x) { return this.base + x; } };
var bound = function (a, b) { return this.base + a + b; }.bind(o, 1);
var r = [];
r.push(add(2, 3));
r.push(mul(3, 4));
r.push(fact(5));
r.push(c());
r.push(sum(1, 2, 3));
r.push(o.add(5));
r.push(bound(2));
r.push(add.apply(null, [4, 5]));
r.push(add.call(null, 6, 7));
r.push(add.length);
r.push(add.toString().indexOf("function") === 0);
var self = function named(n) { return n <= 0 ? "done" : named(n - 1); };
r.push(self(3));
Response.Write(r.join("|"));
%>
