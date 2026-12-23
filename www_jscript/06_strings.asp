<%@ Language="JScript" %>
<%
var s = "  Hello World  ";
var r = [];
r.push(s.length);
r.push(s.trim());
r.push(s.toUpperCase().length);
r.push("abc".charAt(1));
r.push("abc".charCodeAt(0));
r.push(String.fromCharCode(65, 66));
r.push("a,b,,c".split(",").length);
r.push("a1b2c".split(/\d/).join("-"));
r.push("hello".replace("l", "L"));
r.push("hello".replace(/l/g, "L"));
r.push("john smith".replace(/(\w+)\s(\w+)/, "$2 $1"));
r.push("abc".concat("y", "z"));
r.push("abcabc".indexOf("c"));
r.push("abcabc".lastIndexOf("c"));
r.push("abcdef".substring(2, 4));
r.push("abcdef".substr(2, 3));
r.push("abcdef".slice(-2));
r.push("A".localeCompare("B") < 0);
r.push(("abc").bold().indexOf("<b>") === 0);
r.push("x".replace(/x/, "$$"));
r.push("abc".toLowerCase().toUpperCase());
r.push("<a&b>".replace(/[<&>]/g, function (m) { return m === "<" ? "[" : (m === ">" ? "]" : "&amp;"); }));
Response.Write(r.join("|"));
%>
