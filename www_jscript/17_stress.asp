<%@ Language="JScript" %>
<%
// A longer program that exercises the engine the way real pages do:
// recursion, closures, prototype chains, exceptions, regexp callbacks and
// interop with VBScript below.
function fib(n) { return n < 2 ? n : fib(n - 1) + fib(n - 2); }

function makeCounter() {
    var n = 0;
    return function () { return ++n; };
}
var counter = makeCounter();
counter(); counter();
Response.Write("fib:" + fib(15) + " counter:" + counter() + "|");

function Shape(name) { this.name = name; }
Shape.prototype.describe = function () { return "shape " + this.name; };
function Circle(r) { Shape.call(this, "circle"); this.r = r; }
Circle.prototype = new Shape("circle");
Circle.prototype.area = function () { return Math.round(Math.PI * this.r * this.r); };
var c = new Circle(2);
Response.Write(c.describe() + "/" + c.area() + "/" + (c instanceof Circle) + (c instanceof Shape) + "|");

var log = [];
try {
    try {
        throw new Error("inner");
    } finally {
        log.push("finally");
    }
} catch (e) {
    log.push(e.message);
}
Response.Write(log.join(",") + "|");

var words = "the quick brown fox jumps over the lazy dog".split(" ");
var caps = words.map(function (w) { return w.charAt(0).toUpperCase() + w.slice(1); });
Response.Write(caps.join(" ") + "|");
Response.Write("the cat sat".replace(/\b\w/g, function (m) { return m.toUpperCase(); }) + "|");

var data = { list: [3, 1, 2], flag: true };
data.list.sort(function (a, b) { return a - b; });
data.list.push(4);
Response.Write(JSON.stringify(data) + "|");

var total = 0;
for (var i = 1; i <= 10000; i++) { total += i % 7; }
Response.Write(total + "|");

var d = new Date(Date.UTC(2026, 0, 1));
d.setUTCDate(d.getUTCDate() + 45);
Response.Write(d.getUTCFullYear() + "-" + (d.getUTCMonth() + 1) + "-" + d.getUTCDate() + "|");

Response.Write(VbShout("js talking to vb") + "|");
Response.Write(typeof c.describe + "," + typeof undefinedThing + "," + (data.list.length) + "|");
%>
<% Response.Write("html-between:" + fib(10) + "|") %>
<%
// Functions defined after the call site still work: declarations are hoisted.
Response.Write(later(3) + "|");
function later(x) { return x * x; }
%>
<script runat="server" language="VBScript">
Function VbShout(s)
    VbShout = UCase(s)
End Function
</script>
