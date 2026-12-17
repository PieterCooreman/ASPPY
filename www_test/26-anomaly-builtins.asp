<%@LANGUAGE="VBSCRIPT" CODEPAGE="65001"%>
<%
Option Explicit
%>
<!--#include file="includes/helpers.asp"-->
<!--#include file="includes/expect.asp"-->
<%
' ============================================================================
' 26-anomaly-builtins.asp - Anomaly hunt, level 2: conversion & string builtins
' ----------------------------------------------------------------------------
' Conversion functions (CInt/CLng/CBool/CStr ...), rounding, numeric display,
' and the string library - with all their edge cases: Null in / Null out,
' negative lengths, zero-length search strings, Replace's start argument that
' TRUNCATES the result, Trim that only strips spaces, and so on.
' Expected values = genuine VBScript 5.8 on IIS.
' ============================================================================
Dim PageTitle : PageTitle = "Anomaly hunt 2 - Builtins"
%>
<!--#include file="includes/header.asp"-->
<h1>Anomaly hunt 2 &mdash; conversion and string builtins</h1>
<p class="lead">Expected column = genuine VBScript 5.8 / IIS behaviour (quirks included).</p>
<%
TableStart "Conversion and rounding"
ExpectEval "CInt(2.5)", "Integer:2"
ExpectEval "CInt(3.5)", "Integer:4"
ExpectEval "CInt(-2.5)", "Integer:-2"
ExpectEval "CInt(""  12  "")", "Integer:12"
ExpectEval "CInt("""")", "ERR 13"
ExpectEval "CInt(32767.5)", "ERR 6"
ExpectEval "CInt(Null)", "ERR 94"
ExpectEval "CInt(Empty)", "Integer:0"
ExpectEval "CInt(True)", "Integer:-1"
ExpectEval "CLng(""2.5"")", "Long:2"
ExpectEval "CLng(""&H10"")", "Long:16"
ExpectEval "CByte(255)", "Byte:255"
ExpectEval "CByte(256)", "ERR 6"
ExpectEval "CByte(-1)", "ERR 6"
ExpectEval "CDbl(""1e3"")", "Double:1000"
ExpectEval "CBool(""true"")", "Boolean:True"
ExpectEval "CBool(""1"")", "Boolean:True"
ExpectEval "CBool(""0"")", "Boolean:False"
ExpectEval "CBool(""yes"")", "ERR 13"
ExpectEval "CBool(0.1)", "Boolean:True"
ExpectEval "CStr(Null)", "ERR 94"
ExpectEval "CStr(Empty)", "String:"
ExpectEval "Round(2.5)", "Double:2"
ExpectEval "Round(3.5)", "Double:4"
ExpectEval "Round(0.125, 2)", "Double:0.12"
ExpectEval "Round(-2.5)", "Double:-2"
ExpectEval "Int(-1.5)", "Double:-2"
ExpectEval "Fix(-1.5)", "Double:-1"
ExpectEval "Int(7)", "Integer:7"
ExpectEval "Abs(-32768)", "Long:32768"
ExpectEval "Sgn(-0.5)", "Integer:-1"
ExpectEval "Hex(255)", "String:FF"
ExpectEval "Hex(-1)", "String:FFFF"
ExpectEval "Hex(65535)", "String:FFFF"
ExpectEval "Hex(-32769)", "String:FFFF7FFF"
ExpectEval "Oct(8)", "String:10"
ExpectEval "Hex(Null)", "Null"
TableEnd

TableStart "Number to string (15 significant digits)"
ExpectEval "CStr(1 / 3)", "String:0.333333333333333"
ExpectEval "CStr(2 / 3)", "String:0.666666666666667"
ExpectEval "CStr(1E15)", "String:1E+15"
ExpectEval "CStr(999999999999999)", "String:999999999999999"
ExpectEval "CStr(123456789012345678)", "String:1.23456789012346E+17"
ExpectEval "CStr(1E20)", "String:1E+20"
ExpectEval "CStr(1.5E-10)", "String:0.00000000015"   ' measured on IIS
ExpectEval "CStr(1.5E-15)", "String:1.5E-15"         ' measured on IIS
ExpectEval "CStr(1.5E-16)", "String:1.5E-16"         ' measured on IIS
ExpectEval "CStr(1E-5)", "String:0.00001"             ' measured on IIS
ExpectEval "CStr(1E-15)", "String:0.000000000000001"   ' measured on IIS
ExpectEval "CStr(1E-16)", "String:1E-16"   ' measured on IIS
ExpectEval "CStr(1.5E-14)", "String:0.000000000000015"   ' measured on IIS
ExpectEval "CStr(1.2345678E-10)", "String:1.2345678E-10"   ' measured on IIS
ExpectEval "CStr(1.2345678901E-8)", "String:1.2345678901E-08"   ' measured on IIS
ExpectEval "CStr(100 * 1.1)", "String:110"
ExpectEval "CStr(-0.5)", "String:-0.5"
TableEnd

TableStart "Type tests"
ExpectEval "IsNumeric(""1e3"")", "Boolean:True"
ExpectEval "IsNumeric(""&H10"")", "Boolean:True"
ExpectEval "IsNumeric("""")", "Boolean:False"
ExpectEval "IsNumeric("" "")", "Boolean:False"
ExpectEval "IsNumeric(Empty)", "Boolean:True"
ExpectEval "IsNumeric(Null)", "Boolean:False"
ExpectEval "IsNumeric(True)", "Boolean:True"
ExpectEval "IsNumeric(""12abc"")", "Boolean:False"
ExpectEval "IsEmpty("""")", "Boolean:False"
ExpectEval "IsArray(Array())", "Boolean:True"
ExpectEval "VarType(Array())", "Integer:8204"
ExpectEval "VarType(Nothing)", "Integer:9"
ExpectEval "TypeName(Nothing)", "String:Nothing"
ExpectEval "VarType(CByte(1))", "Integer:17"
ExpectEval "VarType(CCur(1))", "Integer:6"
ExpectEval "TypeName(CCur(1.5))", "String:Currency"
ExpectEval "TypeName(CSng(1.5))", "String:Single"
TableEnd

TableStart "String functions"
ExpectEval "Len(123)", "Long:3"
ExpectEval "Len(Empty)", "Long:0"
ExpectEval "Len(Null)", "Null"
ExpectEval "Len(-1.5)", "Long:4"
ExpectEval "Mid(""abc"", 5)", "String:"
ExpectEval "Mid(""abc"", 2, 100)", "String:bc"
ExpectEval "Mid(""abc"", 0)", "ERR 5"
ExpectEval "Mid(Null, 1)", "Null"
ExpectEval "Left(""abc"", -1)", "ERR 5"
ExpectEval "Left(""abc"", 10)", "String:abc"
ExpectEval "Right(""abc"", 0)", "String:"
ExpectEval "Left(Null, 1)", "Null"
ExpectEval "InStr(""abc"", """")", "Long:1"
ExpectEval "InStr(""abcabc"", ""c"")", "Long:3"
ExpectEval "InStr(4, ""abcabc"", ""c"")", "Long:6"
ExpectEval "InStr(1, ""ABC"", ""b"", 1)", "Long:2"
ExpectEval "InStr(1, ""ABC"", ""b"")", "Long:0"
ExpectEval "InStr(Null, ""a"")", "Null"
ExpectEval "InStr(0, ""abc"", ""a"")", "ERR 5"
ExpectEval "InStrRev(""abcabc"", ""b"")", "Long:5"
ExpectEval "InStrRev(""abcabc"", ""b"", 4)", "Long:2"
ExpectEval "Replace(""aaa"", ""a"", ""b"", 2)", "String:bb"
ExpectEval "Replace(""abcabc"", ""b"", ""X"", 1, 1)", "String:aXcabc"
ExpectEval "Replace(""abcabc"", ""B"", ""X"", 1, -1, 1)", "String:aXcaXc"
ExpectEval "Replace(""abc"", """", ""X"")", "String:abc"
ExpectEval "Replace(Null, ""a"", ""b"")", "ERR 94"
ExpectEval "Trim(""  a  "")", "String:a"
ExpectEval "Len(Trim(vbTab & ""a""))", "Long:2"
ExpectEval "Len(LTrim(vbCrLf & ""a""))", "Long:3"
ExpectEval "String(3, ""ab"")", "String:aaa"
ExpectEval "String(2, 65)", "String:AA"
ExpectEval "Space(3) & ""|""", "String:   |"
ExpectEval "StrReverse(""abc"")", "String:cba"
ExpectEval "StrComp(""a"", ""A"")", "Integer:1"
ExpectEval "StrComp(""a"", ""A"", 1)", "Integer:0"
ExpectEval "StrComp(""a"", Null)", "Null"
ExpectEval "LCase(Null)", "Null"
ExpectEval "UCase(12)", "String:12"
ExpectEval "Asc(""A"")", "Integer:65"
ExpectEval "Asc(""ABC"")", "Integer:65"
ExpectEval "Asc("""")", "ERR 5"
ExpectEval "AscW(""€"")", "Integer:8364"
ExpectEval "ChrW(8364) = ""€""", "Boolean:True"
ExpectEval "Chr(256)", "ERR 5"
ExpectEval "Escape(""a b&c"")", "String:a%20b%26c"
ExpectEval "Escape(""@*_+-./"")", "String:@*_+-./"
ExpectEval "Escape(""é€"")", "String:%E9%u20AC"
ExpectEval "Unescape(""%41%u20AC"")", "String:A€"
TableEnd

TableStart "Split / Join / Filter"
ExpectEval "UBound(Split(""""))", "Long:-1"
ExpectEval "UBound(Split(""a,,b"", "",""))", "Long:2"
ExpectEval "UBound(Split(""a,b,c"", "","", 2))", "Long:1"
ExpectEval "Split(""a,b,c"", "","", 2)(1)", "String:b,c"
ExpectEval "Split(""aXbxc"", ""x"", -1, 1)(1)", "String:b"
ExpectEval "UBound(Split(""abc"", """"))", "Long:0"
ExpectEval "Join(Array(1, 2, 3))", "String:1 2 3"
ExpectEval "Join(Array(), ""-"")", "String:"
ExpectEval "Join(Array(""a"", Null, ""b""), ""-"")", "ERR 13"   ' measured on IIS
ExpectEval "UBound(Filter(Array(""ab"", ""cd"", ""xa""), ""a""))", "Long:1"
ExpectEval "Filter(Array(""ab"", ""cd"", ""xa""), ""a"", False)(0)", "String:cd"
ExpectEval "UBound(Filter(Array(""AB""), ""a"", True, 1))", "Long:0"
ExpectEval "UBound(Array())", "Long:-1"
ExpectEval "LBound(Array(1))", "Long:0"
ExpectEval "UBound(""abc"")", "ERR 13"
TableEnd

TableStart "Server object (CODEPAGE=65001)"
Dim enc
enc = Server.URLEncode("a b&é/")
ExpectShow "Server.URLEncode(""a b&é/"")", enc, "String:a+b%26%C3%A9%2F"
enc = Server.HTMLEncode("<a href=""x"">&</a>")
ExpectShow "Server.HTMLEncode(""<a href=""""x"""">&</a>"")", enc, "String:&lt;a href=&quot;x&quot;&gt;&amp;&lt;/a&gt;"
TableEnd

ExpectSummary
%>
<!--#include file="includes/footer.asp"-->
