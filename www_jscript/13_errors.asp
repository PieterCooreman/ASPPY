<%@ Language="JScript" %>
<%
var r = [];
try { throw new Error("boom"); } catch (e) { r.push(e.message); }
try { throw "plain"; } catch (e) { r.push(e); }
try { null.x; } catch (e) { r.push(e instanceof TypeError); }
try { notDefined(); } catch (e) { r.push(e instanceof ReferenceError); }
try { r.push(eval("1+")); } catch (e) { r.push(e instanceof SyntaxError); }
var order = [];
try { order.push("t"); throw 1; } catch (e) { order.push("c"); } finally { order.push("f"); }
r.push(order.join(""));
function thrower() { throw new TypeError("deep"); }
try { thrower(); } catch (e) { r.push(e.name + ":" + e.message); }
r.push((function () { try { return "ret"; } finally { } })());
var nested = [];
try {
  try { throw new Error("inner"); }
  finally { nested.push("inner-finally"); }
} catch (e) { nested.push("caught-" + e.message); }
r.push(nested.join(","));
try { decodeURIComponent("%"); } catch (e) { r.push(e instanceof URIError); }
Response.Write(r.join("|"));
%>
