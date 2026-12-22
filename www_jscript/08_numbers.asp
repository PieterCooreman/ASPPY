<%@ Language="JScript" %>
<%
var r = [];
r.push((255).toString(16));
r.push((255).toString(2).length);
r.push((1.005).toFixed(2));
r.push((1234.5678).toFixed(1));
r.push((12345).toExponential(2));
r.push(parseInt("42px"));
r.push(parseInt("0x1f"));
r.push(parseInt("1f", 16));
r.push(parseInt("08"));
r.push(parseFloat("3.14abc"));
r.push(isNaN(NaN) + "," + isNaN("123") + "," + isFinite("abc"));
r.push(Number("12") + "|" + Number("") + "|" + Number("x"));
r.push(Math.max(1, 5, 3) + "," + Math.min(1, 5, 3));
r.push(Math.round(2.5) + "," + Math.round(-2.5));
r.push(Math.floor(-1.5) + "," + Math.ceil(-1.5));
r.push(Math.abs(-3) + "," + Math.pow(2, 10));
r.push(Math.sqrt(16));
r.push((Math.PI).toFixed(4));
r.push((0.0000001).toString());
r.push((1e21).toString());
r.push(String(-1.5e-7));
r.push((1234.5678).toPrecision(3));
r.push(Number.MAX_VALUE > 0);
Response.Write(r.join("~"));
%>
