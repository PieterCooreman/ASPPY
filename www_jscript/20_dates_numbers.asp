<%@ Language="JScript" %>
<%
// Dates, text and numbers as IIS's JScript 5.8 reports them.
var d = new Date(2020, 0, 31, 10, 5, 3);
Response.Write(d.toString() + "|");
Response.Write(d.getTimezoneOffset() + "|");
Response.Write(new Date("1/31/2020 3:04 PM").getHours() + ":");
Response.Write(new Date("Fri, 31 Jan 2020 09:05:03 GMT").getUTCHours() + "|");
Response.Write(new Date(d.toString()).getTime() === d.getTime());
Response.Write("\n");

// match/exec results are arrays, and RegExp.$1 is set.
var parts = "a1b22c".split(/\d+/);
Response.Write(parts.join(",") + "|");
"x7".match(/(\d)/);
Response.Write(RegExp.$1 + "|" + /(\d)(y)?/.exec("x7y").join("-"));
Response.Write("\n");

// JScript rounds the decimal text and writes fractions in the target base.
Response.Write((2.5).toFixed(0) + "|" + (1.005).toFixed(2) + "|" + (0.5).toString(2));
Response.Write("|" + Math.log(0) + "|" + "x".anchor("n"));
Response.Write("\n");

// arguments[i] and the parameter are the same slot.
function bump(a) { arguments[0] = a + 1; return a; }
Response.Write(bump(1) + "|" + parseInt("010"));
Response.Write("\n");
%>
