<%@ LANGUAGE="JScript" CODEPAGE="65001" %>
<%
Response.ContentType="text/plain";
Response.Charset="utf-8";
var g=String(Request.QueryString("g")),N=0,rs=null;
function esc(s){s=String(s);var r="";for(var i=0;i<s.length;i++){var c=s.charCodeAt(i);r+=(c<32||c>126)?"{"+c.toString(16)+"}":s.charAt(i)}return r}
function F(v){
if(v===null)return "null";
var t=typeof v;
if(t=="undefined")return t;
if(t=="number")return (v===0&&1/v<0)?"n-0":"n"+v;
if(t=="string")return "s"+esc(v);
if(t=="boolean")return "b"+v;
var a=false;try{a=v instanceof Array}catch(e){}
if(a){var r=[];for(var i=0;i<v.length;i++)r[i]=F(v[i]);return "["+r.join(",")+"]"}
try{return t+":"+esc(v)}catch(e){return t+":?"}
}
function T(c){
try{return F(eval(c))}catch(e){
if(e&&typeof e=="object"&&e.number!==undefined)return "E"+(e.number&0xFFFF);
return "E"+F(e)}
}
if(g=="asp"){
rs=Server.CreateObject("ADODB.Recordset");
rs.Fields.Append("qty",3,4,32);
rs.Fields.Append("n",200,50,32);
rs.Fields.Append("s",200,50,32);
rs.Fields.Append("dt",7,8,32);
rs.Fields.Append("f",5,8,32);
rs.Fields.Append("b",11,2,32);
rs.CursorLocation=3;
rs.Open();
rs.AddNew();
rs("qty").Value=3;
rs("n").Value=null;
rs("s").Value="txt";
rs("dt").Value="2020-01-31 10:05:03";
rs("f").Value=1.5;
rs("b").Value=true;
rs.Update();
rs.MoveFirst();
}
var fso=Server.CreateObject("Scripting.FileSystemObject");
var ts=fso.OpenTextFile(Server.MapPath("jsp_"+g+".txt"),1);
var from=Number(String(Request.QueryString("from")))||1;
while(!ts.AtEndOfStream){
var line=ts.ReadLine();N++;
if(N>=from){Response.Write(N+" ");Response.Write(T(line)+"\n")}
}
ts.Close();
Response.Write("DONE "+N+"\n");
%>
