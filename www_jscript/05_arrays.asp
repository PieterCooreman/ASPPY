<%@ Language="JScript" %>
<%
var a = [3, 1, 2];
var r = [];
r.push(a.length);
a.push(4, 5);
r.push(a.join(","));
r.push(a.pop());
r.push(a.shift());
r.push(a.join(","));
a.unshift(9);
r.push(a.join(","));
r.push(a.slice(1, 3).join(","));
r.push(a.indexOf(2));
r.push([1, 2, 3].concat([4, [5]]).length);
r.push([3, 1, 10, 2].sort().join(","));
r.push([3, 1, 10, 2].sort(function (x, y) { return x - y; }).join(","));
r.push([1, 2, 3].reverse().join(""));
r.push([1, 2, 3, 4].splice(1, 2, "x").join(","));
r.push([1, 2, 3].map(function (x) { return x * 2; }).join(","));
r.push([1, 2, 3, 4].filter(function (x) { return x % 2 === 0; }).join(","));
r.push([1, 2, 3].reduce(function (s, x) { return s + x; }, 0));
r.push([1, 2, 3].some(function (x) { return x > 2; }) + "," + [1, 2, 3].every(function (x) { return x > 0; }));
r.push(Array.isArray([]) + "," + Array.isArray("x"));
r.push(new Array(3).length);
r.push(Array(1, 2).join(""));
var h = [1, 2, 3];
delete h[1];
r.push(h.length + "," + (1 in h));
Response.Write(r.join("|"));
%>
