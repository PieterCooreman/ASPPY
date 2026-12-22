<%@ Language="JScript" %>
<%
// Collections are the one place where Classic ASP leaks COM into JScript:
// For Each walks KEYS, and VBArray is the usual way to get a JScript array.
var keys = [];
var e = new Enumerator(Request.QueryString);
for (; !e.atEnd(); e.moveNext()) { keys.push(e.item()); }
Response.Write(keys.sort().join(",") + "|");

var va = new VBArray(Request.QueryString);
Response.Write(va.dimensions() + "/" + va.lbound() + "/" + va.ubound() + "|");
Response.Write(va.toArray().sort().join("+") + "|");

// Server.CreateObject is ActiveXObject in JScript.
var dict = Server.CreateObject("Scripting.Dictionary");
dict.Add("one", 1);
dict.Add("two", 2);
var names = new Enumerator(dict);
var out = [];
for (; !names.atEnd(); names.moveNext()) { out.push(names.item()); }
Response.Write(out.sort().join(",") + "/" + dict.Count + "/" + dict("two") + "|");

// Session and Application are plain default-member collections: read and
// write with obj("name"). An unset key reads as Empty, which JScript sees as
// undefined - so initialise before counting, exactly as IIS requires.
Session("n") = 1;
Session("n") = Session("n") + 1;
Response.Write("session:" + Session("n") + "|");

// An unset Application key reads as Empty, which JScript sees as undefined.
Response.Write("app-missing:" + typeof Application("no_such_key") + "|");

Response.Write(Server.HTMLEncode("<i>x</i>") + "/" + Request.ServerVariables("REQUEST_METHOD") + "|");
%>
