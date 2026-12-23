<%@ Language="JScript" %>
<%
var r = [];
r.push(typeof 1);
r.push(typeof "s");
r.push(typeof true);
r.push(typeof undefined);
r.push(typeof null);
r.push(typeof {});
r.push(typeof []);
r.push(typeof function () {});
r.push(null == undefined);
r.push(null === undefined);
r.push(0 == "");
r.push(0 === "");
r.push("1" == 1);
r.push("1" === 1);
r.push(NaN == NaN);
r.push([] == "");
r.push([1] == 1);
r.push(!!"");
r.push(!!"x");
r.push(!!0);
r.push(!![]);
r.push(1 + true);
r.push("5" * "2");
r.push("5" + 2);
r.push(true + true);
r.push(void 0 === undefined);
r.push((function () { return this === undefined; })());
Response.Write(r.join("|"));
%>
