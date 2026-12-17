<%@LANGUAGE="VBSCRIPT" CODEPAGE="65001"%>
<%
Option Explicit
%>
<!--#include file="includes/helpers.asp"-->
<!--#include file="includes/expect.asp"-->
<%
' ============================================================================
' 25-anomaly-operators.asp - Anomaly hunt, level 1: literals, operators, types
' ----------------------------------------------------------------------------
' The first of a series of pages (25-30) that go from simple to advanced and
' compare ASPPY against what real VBScript 5.8 on IIS answers. Every expected
' value is VBScript's own behaviour - quirks included (-2^2 is -4, 7.5 \ 2 is 4,
' True is -1, Integer overflow promotes to Long ...). A FAIL is an ASPPY
' deviation from IIS.
'
' Each expression is written as a string and run through Eval, so one broken
' operator cannot take the whole page down; the result is shown as
' "Subtype:value" so wrong subtypes are caught too.
' ============================================================================
Dim PageTitle : PageTitle = "Anomaly hunt 1 - Operators & types"
%>
<!--#include file="includes/header.asp"-->
<h1>Anomaly hunt 1 &mdash; operators, literals and subtypes</h1>
<p class="lead">Expected column = genuine VBScript 5.8 / IIS behaviour (quirks included).</p>
<%
TableStart "Literal subtypes"
ExpectEval "1", "Integer:1"
ExpectEval "32767", "Integer:32767"
ExpectEval "32768", "Long:32768"
ExpectEval "2147483647", "Long:2147483647"
ExpectEval "2147483648", "Double:2147483648"
ExpectEval "1.5", "Double:1.5"
ExpectEval "&HFF", "Integer:255"
ExpectEval "&HFFFF", "Integer:-1"
ExpectEval "&H8000", "Long:-32768"   ' measured on IIS
ExpectEval "&H10000", "Long:65536"
ExpectEval "CLng(&HFFFFFFFF)", "Long:-1"
ExpectEval "&O17", "Integer:15"
ExpectEval "1E3", "Double:1000"
ExpectEval "True", "Boolean:True"
ExpectEval """""", "String:"
ExpectEval "Empty", "Empty"
ExpectEval "Null", "Null"
TableEnd

TableStart "Arithmetic and result subtypes"
ExpectEval "32767 + 1", "Long:32768"
ExpectEval "2147483647 + 1", "Double:2147483648"
ExpectEval "-32768 - 1", "Long:-32769"
ExpectEval "200 * 200", "Long:40000"
ExpectEval "7 / 2", "Double:3.5"
ExpectEval "6 / 2", "Double:3"
ExpectEval "7 \ 2", "Integer:3"
ExpectEval "-7 \ 2", "Integer:-3"
ExpectEval "7.5 \ 2", "Long:4"
ExpectEval "6.5 \ 2", "Long:3"
ExpectEval "5 Mod 3", "Integer:2"
ExpectEval "-5 Mod 3", "Integer:-2"
ExpectEval "5 Mod -3", "Integer:2"
ExpectEval "5.5 Mod 2", "Long:0"
ExpectEval "2 ^ 3", "Double:8"
ExpectEval "-2 ^ 2", "Double:4"   ' measured on IIS: unary minus binds tighter than ^
ExpectEval "2 ^ -1", "Double:0.5"
ExpectEval "2 ^ 3 ^ 2", "Double:64"
ExpectEval "- - 3", "Integer:3"
ExpectEval "True + True", "Integer:-2"
ExpectEval "Empty + 1", "Integer:1"
ExpectEval "Null + 1", "Null"
ExpectEval "1 / 0", "ERR 11"
ExpectEval "1 \ 0", "ERR 11"
ExpectEval "1 Mod 0", "ERR 11"
ExpectEval "0 / 0", "ERR 6"
ExpectEval "0.1 + 0.2 = 0.3", "Boolean:False"
ExpectEval "CStr(0.1 + 0.2)", "String:0.3"
TableEnd

TableStart "Operator precedence"
ExpectEval "2 + 3 * 4", "Integer:14"
ExpectEval "10 Mod 3 * 2", "Integer:4"
ExpectEval "2 * 3 Mod 4", "Integer:2"
ExpectEval "7 \ 2 * 2", "Integer:1"
ExpectEval "10 / 4 \ 1", "Long:2"
ExpectEval """a"" & 1 + 2", "String:a3"
ExpectEval "1 + 2 & 3", "String:33"
ExpectEval "1 < 2 And 2 < 3", "Boolean:True"
ExpectEval "Not 1 = 2", "Boolean:True"
ExpectEval "Not 0", "Integer:-1"
ExpectEval "Not 5", "Integer:-6"
ExpectEval "5 And 3", "Integer:1"
ExpectEval "5 Or 3", "Integer:7"
ExpectEval "5 Xor 3", "Integer:6"
ExpectEval "6 Eqv 3", "Integer:-6"
ExpectEval "6 Imp 3", "Integer:-5"
ExpectEval "True And 1", "Integer:1"
ExpectEval "Null And False", "Boolean:False"
ExpectEval "Null Or True", "Boolean:True"
ExpectEval "Null And True", "Null"
ExpectEval "Not Null", "Null"
TableEnd

TableStart "+ versus & and string/number coercion"
ExpectEval """1"" + 2", "Double:3"
ExpectEval """1"" + ""2""", "String:12"
ExpectEval "1 & 2", "String:12"
ExpectEval """a"" + 2", "ERR 13"
ExpectEval "Null & ""a""", "String:a"
ExpectEval "Null & Null", "Null"
ExpectEval "Empty & Empty", "String:"
ExpectEval """ 12 "" * 1", "Double:12"
ExpectEval """&H10"" + 0", "Double:16"
ExpectEval """1e2"" + 0", "Double:100"
ExpectEval """"" + 0", "ERR 13"
ExpectEval "(True & """") = CStr(True)", "Boolean:True"   ' the text itself is locale-dependent ("Waar" on Dutch Windows)
TableEnd

TableStart "Comparisons"
ExpectEval """abc"" < ""abd""", "Boolean:True"
ExpectEval """a"" < ""B""", "Boolean:False"
ExpectEval """A"" = ""a""", "Boolean:False"
ExpectEval """"" = Empty", "Boolean:True"
ExpectEval "0 = Empty", "Boolean:True"
ExpectEval "Null = Null", "Null"
ExpectEval "IsNull(Null = Null)", "Boolean:True"
ExpectEval "True = -1", "Boolean:True"
ExpectEval "True = 1", "Boolean:False"
ExpectEval "10 = ""10""", "Boolean:True"
ExpectEval "10 < ""9""", "Boolean:False"
ExpectEval "1 = 1.0", "Boolean:True"
TableEnd

' Variables (not literals) take a different comparison path in VBScript:
' a numeric Variant compared with a string Variant is ALWAYS less than it.
TableStart "Comparisons between variables (no literal involved)"
Dim n10, s10, s9
n10 = 10 : s10 = "10" : s9 = "9"
ExpectShow "n10 = s10   (10 vs ""10"")", (n10 = s10), "Boolean:False"
ExpectShow "n10 < s9    (10 vs ""9"")", (n10 < s9), "Boolean:True"
ExpectShow "s9 > n10", (s9 > n10), "Boolean:True"
ExpectShow "CStr(n10) = s10", (CStr(n10) = s10), "Boolean:True"
ExpectShow "n10 = CInt(s10)", (n10 = CInt(s10)), "Boolean:True"
TableEnd

ExpectSummary
%>
<!--#include file="includes/footer.asp"-->
