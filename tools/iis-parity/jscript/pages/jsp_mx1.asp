<% Response.Write "A1;" %>
<script runat="server" language="JScript">
Response.Write("J1;");
function jf(x){return x*2}
function jarr(){return [1,2,3]}
function jobj(){return {n:7,f:function(a){return a+1}}}
function jnull(){return null}
function jundef(){}
function jdate(){return new Date(2020,0,31)}
function jtype(v){return typeof v}
function jvba(v){return new VBArray(v).toArray().join("-")}
function jadd(a,b){return a+b}
function jthrow(){throw new Error(5,"d")}
function jcallvb(x){return vf(x)*10}
function jreq(k){return Request.QueryString(k)+"!"}
var jv=11;
</script>
<script runat="server" language="VBScript">
Response.Write "V1;"
Function vf(x): vf = x + 1: End Function
Sub P(n, v)
If Err.Number <> 0 Then
Response.Write n & " = ERR " & Err.Number & vbLf
Else
Response.Write n & " = " & v & vbLf
End If
Err.Clear
End Sub
</script>
<%
Response.Write "A2;" & vbLf
On Error Resume Next
r = "-" : r = jf(4) : P 1, r
r = "-" : r = jv : P 2, r
r = "-" : r = TypeName(jf(1)) : P 3, r
r = "-" : r = TypeName(jarr()) : P 4, r
r = "-" : r = TypeName(jnull()) : P 5, r
r = "-" : r = TypeName(jundef()) : P 6, r
r = "-" : r = TypeName(jdate()) : P 7, r
r = "-" : r = TypeName(jadd("a",1)) : P 8, r
r = "-" : r = TypeName(jadd(1,0.5)) : P 9, r
r = "-" : r = jobj().n : P 10, r
r = "-" : r = jobj().f(2) : P 11, r
r = "-" : r = jarr().length : P 12, r
r = "-" : r = jarr() : P 13, r
r = "-" : r = jtype(1) : P 14, r
r = "-" : r = jtype("s") : P 15, r
r = "-" : r = jtype(Null) : P 16, r
r = "-" : r = jtype(Empty) : P 17, r
r = "-" : r = jtype(Array(1,2)) : P 18, r
r = "-" : r = jtype(Now) : P 19, r
r = "-" : r = jtype(True) : P 20, r
r = "-" : r = jtype(Nothing) : P 21, r
r = "-" : r = jvba(Array(4,5)) : P 22, r
r = "-" : r = vf(1) : P 23, r
r = "-" : r = JF(2) : P 24, r
r = "-" : r = jnosuch(1) : P 25, r
r = "-" : r = jthrow() : P 26, r
r = "-" : r = IsObject(jobj()) : P 27, r
r = "-" : r = jdate() : P 28, r
r = "-" : r = jcallvb(3) : P 29, r
r = "-" : r = jreq("one") : P 30, r
%>
END
