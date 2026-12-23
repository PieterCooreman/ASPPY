<%@ Language="JScript" %>
<%
var r = [];
r.push(Request.QueryString("q"));
r.push(Request.QueryString("missing"));
r.push(Request.Form("f"));
r.push(Request.ServerVariables("REQUEST_METHOD"));
r.push(Server.HTMLEncode("<b>&"));
r.push(Server.URLEncode("a b&c"));
r.push(typeof Server.MapPath("/x.asp"));
Session("n") = 5;
r.push(Session("n"));
Application("m") = "app";
r.push(Application("m"));
var d = Server.CreateObject("Scripting.Dictionary");
d.Add("k", "v");
r.push(d("k"));
r.push(d.Exists("k"));
r.push(d.Count);
r.push(typeof Server.CreateObject);
r.push(typeof Response.Cookies);
Response.Write(r.join("|"));
%>
