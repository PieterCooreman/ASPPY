<%@ LANGUAGE="JScript" %>
<script runat="server" language="VBScript">
Response.Write "V1;"
Function vadd(a,b): vadd = a + b: End Function
Function varr(): varr = Array(1,"b"): End Function
Function vnull(): vnull = Null: End Function
Function vdate(): vdate = DateSerial(2020,1,31): End Function
Function vtype(x): vtype = TypeName(x): End Function
Sub vsub(x): Response.Write "sub" & x & ";": End Sub
Function vprop(o): vprop = o.n: End Function
Function vcall(f): vcall = f(4): End Function
Function vlen(a): vlen = a.length: End Function
Function verr(): Err.Raise 1234, "s", "d": End Function
Function vstr(x): vstr = CStr(x): End Function
Function vset(x): x = 99: End Function
Dim vv: vv = 9
</script>
<script runat="server" language="JScript">
Response.Write("J1;");
function late(){return "late"}
function vbyref(){var q=1;vset(q);return q}
</script>
<%
Response.Write("A1;\n");
function p(n,f){var r;try{r=String(f())}catch(e){r="ERR "+(e.number&0xFFFF)}Response.Write(n+" = "+r+"\n")}
p(1,function(){return late()});
p(2,function(){return vadd(1,2)});
p(3,function(){return typeof varr()});
p(4,function(){return new VBArray(varr()).toArray().join("+")});
p(5,function(){return vnull()});
p(6,function(){return typeof vdate()});
p(7,function(){return new Date(vdate()).getMonth()});
p(8,function(){return vtype(1)});
p(9,function(){return vtype(1.5)});
p(10,function(){return vtype("s")});
p(11,function(){return vtype(null)});
p(12,function(){return vtype(undefined)});
p(13,function(){return vtype(true)});
p(14,function(){return vtype([1])});
p(15,function(){return vtype({})});
p(16,function(){return vtype(new Date())});
p(17,function(){return vtype(function(){})});
p(18,function(){return vtype(NaN)});
p(19,function(){return vsub(5)});
p(20,function(){return typeof vv});
p(21,function(){return vv});
p(22,function(){return VADD(3,4)});
p(23,function(){return vtype(3000000000)});
p(24,function(){return vtype(1.0)});
p(25,function(){return vprop({n:5})});
p(26,function(){return vcall(function(a){return a+1})});
p(27,function(){return vlen([1,2,3])});
p(28,function(){return vtype(Request.QueryString("one"))});
p(29,function(){return verr()});
p(30,function(){return vstr(1.5)});
p(31,function(){return vstr(true)});
p(32,function(){return vstr(new Date(2020,0,31))});
p(33,function(){return vbyref()});
%>
END
