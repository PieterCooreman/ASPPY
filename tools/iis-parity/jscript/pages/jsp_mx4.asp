<%@ LANGUAGE="JScript" %>
<%
function p(n,f){Response.Write(n+" = ");try{f()}catch(e){Response.Write("ERR "+(e.number&0xFFFF))}Response.Write("\n")}
p(1,function(){Response.Write("a","b")});
p(2,function(){Response.Write(null)});
p(3,function(){Response.Write(undefined)});
p(4,function(){Response.Write(1.0)});
p(5,function(){Response.Write(1e21)});
p(6,function(){Response.Write(0.1)});
p(7,function(){Response.Write(true)});
p(8,function(){Response.Write([1,2])});
p(9,function(){Response.Write(new Date(2020,0,31))});
p(10,function(){Response.Write({})});
p(11,function(){Response.Write(function(){return 1})});
p(12,function(){Response.Write(Request.QueryString("one"))});
p(13,function(){Response.Write(Request.QueryString("nope"))});
p(14,function(){Response.Write(new String("x"))});
%>
