<%@LANGUAGE="VBSCRIPT" CODEPAGE="65001"%>
<%
Option Explicit
%>
<!--#include file="includes/helpers.asp"-->
<!--#include file="includes/expect.asp"-->
<%
' ============================================================================
' 27-anomaly-statements.asp - Anomaly hunt, level 3: statements & procedures
' ----------------------------------------------------------------------------
' Syntax and statement semantics that a re-implementation can easily get
' subtly wrong: single-line If with ':' (every statement after Then is
' conditional), the loop counter after For, loop bounds evaluated once,
' ByRef by default, parentheses that silently turn ByRef into ByVal, arrays
' copied on assignment, [bracketed identifiers], Exit statements, and the
' default return value of a Function.
' Expected values = genuine VBScript 5.8 on IIS.
' ============================================================================
Dim PageTitle : PageTitle = "Anomaly hunt 3 - Statements & procedures"
%>
<!--#include file="includes/header.asp"-->
<h1>Anomaly hunt 3 &mdash; statements and procedures</h1>
<p class="lead">Expected column = genuine VBScript 5.8 / IIS behaviour (quirks included).</p>
<%
Dim a, b, c, i, n, s, arr, arr2

' ---------------------------------------------------------------- If / ':'
TableStart "Single-line If and colons"
a = 0 : b = 0
If False Then a = 1 : b = 2
ExpectShow "If False Then a = 1 : b = 2  -> b", b, "Integer:0"
a = 0 : b = 0 : c = 0
If False Then a = 1 Else b = 2 : c = 3
ExpectShow "If False Then a=1 Else b=2 : c=3  -> c", c, "Integer:3"
a = 0 : b = 0 : c = 0
If True Then a = 1 Else b = 2 : c = 3
ExpectShow "If True Then a=1 Else b=2 : c=3  -> c", c, "Integer:0"
a = 0
If True Then If False Then a = 1 Else a = 2
ExpectShow "nested single-line If, Else binds to inner", a, "Integer:2"
a = 0
If 1 Then a = 1
ExpectShow "If 1 Then (numeric condition)", a, "Integer:1"
a = 0
If "True" Then a = 1
ExpectShow "If ""True"" Then (string condition)", a, "Integer:1"
a = 0
If Null Then a = 1 Else a = 2
ExpectShow "If Null Then ... Else (Null is not True)", a, "Integer:2"
a = 0
If Not Null Then a = 1 Else a = 2
ExpectShow "If Not Null Then ... Else", a, "Integer:2"
' Line continuation in the middle of an expression
a = 1 + _
    2 + _
    3
ExpectShow "line continuation", a, "Integer:6"
REM a REM comment line
a = 7 ' trailing comment with a "quote
ExpectShow "comment containing a quote", a, "Integer:7"
TableEnd

' ---------------------------------------------------------------- loops
TableStart "Loops"
For i = 1 To 3 : Next
ExpectShow "For i = 1 To 3 : Next  -> i afterwards", i, "Integer:4"
For i = 3 To 1 : Next
ExpectShow "For i = 3 To 1 (zero iterations) -> i", i, "Integer:3"
n = 3 : c = 0
For i = 1 To n
    n = 10          ' end value was evaluated once; changing n has no effect
    c = c + 1
Next
ExpectShow "For end value evaluated once -> count", c, "Integer:3"
c = 0
For i = 1 To 10
    i = i + 1       ' changing the counter DOES affect the loop
    c = c + 1
Next
ExpectShow "For counter modified inside loop -> count", c, "Integer:5"
c = 0
For i = 0 To 1 Step 0.1
    c = c + 1
Next
ExpectShow "For 0 To 1 Step 0.1 -> iterations", c, "Integer:11"
c = 0
For i = 10 To 1 Step -3
    c = c + 1
Next
ExpectShow "For 10 To 1 Step -3 -> count", c, "Integer:4"
ExpectShow "For 10 To 1 Step -3 -> i", i, "Integer:-2"
c = 0
For i = 1 To 2.5
    c = c + 1
Next
ExpectShow "For 1 To 2.5 -> count", c, "Integer:2"
arr = Array(1, 2, 3)
For Each a In arr
    a = a * 10      ' the element is a copy
Next
ExpectShow "For Each loop variable is a copy -> arr(0)", arr(0), "Integer:1"
ExpectShow "For Each variable is Empty after the loop ends normally (IIS)", a, "Empty"
c = 0
Do
    c = c + 1
    If c = 5 Then Exit Do
Loop
ExpectShow "Do ... Exit Do", c, "Integer:5"
c = 0
Do Until c >= 3 : c = c + 1 : Loop
ExpectShow "Do Until on one line", c, "Integer:3"
c = 10
Do While c < 3
    c = c + 1
Loop
ExpectShow "Do While false at entry -> no iteration", c, "Integer:10"
c = 10
Do
    c = c + 1
Loop While c < 3
ExpectShow "Do ... Loop While runs once", c, "Integer:11"
c = 0
While c < 4
    c = c + 1
Wend
ExpectShow "While ... Wend", c, "Integer:4"
s = ""
For i = 1 To 3
    For n = 1 To 3
        If n = 2 Then Exit For
        s = s & i & n & " "
    Next
Next
ExpectShow "Exit For leaves inner loop only", s, "String:11 21 31 "
TableEnd

' ---------------------------------------------------------------- Select
TableStart "Select Case"
Function Classify(ByVal v)
    Select Case v
        Case 1, 2, 3 : Classify = "small"
        Case "1" : Classify = "string one"
        Case 4 : Classify = "four"
        Case 4 : Classify = "four again"
        Case Else : Classify = "other"
    End Select
End Function
ExpectShow "Select: Case 1, 2, 3 list", Classify(2), "String:small"
ExpectShow "Select: first matching Case wins", Classify(4), "String:four"
ExpectShow "Select: Case Else", Classify(99), "String:other"
ExpectShow "Select: no Case matches Null", Classify(Null), "String:other"
ExpectShow "Select: ""1"" matches Case 1 (literal is converted)", Classify("1"), "String:small"
s = ""
Select Case True
    Case 5 > 10 : s = "a"
    Case 5 > 1 : s = "b"
End Select
ExpectShow "Select Case True idiom", s, "String:b"
TableEnd

' ---------------------------------------------------------------- procedures
Sub IncArg(x)
    x = x + 1
End Sub
Sub IncByVal(ByVal x)
    x = x + 1
End Sub
Function NoReturn()
End Function
Function EarlyExit(ByVal v)
    EarlyExit = "set"
    If v Then Exit Function
    EarlyExit = "end"
End Function
Function Twice(ByVal v)
    Twice = v * 2
End Function
Function Fact(ByVal k)
    If k <= 1 Then Fact = 1 Else Fact = k * Fact(k - 1)
End Function
Function ReadOwnName()
    ReadOwnName = 5
    ReadOwnName = ReadOwnName + 1   ' without parens: reads the return slot
End Function
Function Depth(ByVal k)
    If k = 0 Then Depth = 0 Else Depth = 1 + Depth(k - 1)
End Function
Function ArrFunc()
    ArrFunc = Array("x", "y", "z")
End Function

TableStart "Procedures, ByRef and ByVal"
n = 1 : IncArg n
ExpectShow "IncArg n  (ByRef default)", n, "Integer:2"
n = 1 : Call IncArg(n)
ExpectShow "Call IncArg(n)", n, "Integer:2"
n = 1 : IncArg (n)
ExpectShow "IncArg (n)  (parens = ByVal copy)", n, "Integer:1"
n = 1 : IncArg ((n))
ExpectShow "IncArg ((n))", n, "Integer:1"
n = 1 : IncByVal n
ExpectShow "IncByVal n", n, "Integer:1"
arr = Array(1, 2)
IncArg arr(0)
ExpectShow "IncArg arr(0)  (array element ByRef)", arr(0), "Integer:2"
n = 1 : IncArg n + 0
ExpectShow "IncArg n + 0  (expression)", n, "Integer:1"
ExpectShow "Function without assignment returns Empty", NoReturn(), "Empty"
ExpectShow "Exit Function keeps value set so far", EarlyExit(True), "String:set"
ExpectShow "Function reaches end", EarlyExit(False), "String:end"
ExpectShow "Function name read inside function", ReadOwnName(), "Integer:6"
ExpectShow "Recursion Fact(10)", Fact(10), "Long:3628800"
' Measured on IIS 10: the limit is about 320 nested frames in total (callers
' included, +-1); deeper is error 28 "Out of stack space". Tested with margin. Guarded, so a crash
' in the engine becomes a FAIL row instead of killing the page.
On Error Resume Next
n = Empty : n = Depth(200)
ExpectErr "Depth(200) raises no error", 0
On Error GoTo 0
ExpectShow "Recursion depth 200", n, "Integer:200"
On Error Resume Next
n = Empty : n = Depth(300)
ExpectErr "Depth(300) raises no error", 0
n = Depth(400)
ExpectErr "Depth(400) -> Out of stack space", 28
On Error GoTo 0
ExpectShow "Index a function result: ArrFunc()(1)", ArrFunc()(1), "String:y"
ExpectShow "Call without parens: x = Twice 3?  (Twice(3))", Twice(3), "Integer:6"
TableEnd

' ---------------------------------------------------------------- arrays
TableStart "Arrays"
arr = Array(1, 2, 3)
arr2 = arr
arr2(0) = 99
ExpectShow "Array assignment copies: arr(0) after arr2(0)=99", arr(0), "Integer:1"
Dim fixed(2)
fixed(0) = "a"
ExpectShow "Dim fixed(2) -> UBound", UBound(fixed), "Long:2"
ExpectShow "unassigned element", fixed(1), "Empty"
Erase fixed
ExpectShow "Erase on fixed array resets elements", fixed(0), "Empty"
ExpectShow "Erase on fixed array keeps size", UBound(fixed), "Long:2"
Dim dyn()
ReDim dyn(3)
dyn(3) = "last"
ReDim Preserve dyn(5)
ExpectShow "ReDim Preserve keeps data", dyn(3), "String:last"
ReDim dyn(5)
ExpectShow "ReDim without Preserve clears", dyn(3), "Empty"
Dim grid()
ReDim grid(2, 3)
ExpectShow "UBound(grid, 1)", UBound(grid, 1), "Long:2"
ExpectShow "UBound(grid, 2)", UBound(grid, 2), "Long:3"
grid(1, 2) = "x"
ReDim Preserve grid(2, 5)
ExpectShow "ReDim Preserve last dimension", grid(1, 2), "String:x"
On Error Resume Next
ReDim Preserve grid(4, 5)
ExpectErr "ReDim Preserve first dimension -> subscript out of range", 9
n = grid(9, 0)
ExpectErr "grid(9, 0) out of range", 9
n = arr(-1)
ExpectErr "arr(-1)", 9
Erase dyn
n = UBound(dyn)
ExpectErr "UBound after Erase of dynamic array", 9
On Error GoTo 0
arr = Array("a", "b", "c")
ExpectShow "arr(1.5): Double subscript is rounded half-to-even", arr(1.5), "String:c"
ExpectShow "arr(0.5)", arr(0.5), "String:a"
ExpectShow "arr(Int(1.9)): Int returns a Double here", arr(Int(1.9)), "String:b"
ExpectShow "arr(""1""): numeric string subscript", arr("1"), "String:b"
arr = Array(Array(1, 2), Array(3, 4))
ExpectShow "jagged arr(1)(0)", arr(1)(0), "Integer:3"
TableEnd

' ---------------------------------------------------------------- identifiers
TableStart "Identifiers and literals"
' Bracketed identifiers ([my var]) are legal VBScript 5.x. They are run
' through ExecuteGlobal so that a parser without support for them reports
' a FAIL here instead of a compile error that takes the whole page down.
On Error Resume Next
ExecuteGlobal "Dim [my var] : [my var] = 5"
ExpectErr "ExecuteGlobal ""Dim [my var] : [my var] = 5""", 0
On Error GoTo 0
ExpectEval "[my var]", "Integer:5"
On Error Resume Next
ExecuteGlobal "Dim [Dim] : [Dim] = 6"
ExpectErr "ExecuteGlobal ""Dim [Dim] : [Dim] = 6""  (keyword as identifier)", 0
On Error GoTo 0
ExpectEval "[Dim]", "Integer:6"
Dim CaseTest : casetest = 3
ExpectShow "identifiers are case-insensitive", CASETEST, "Integer:3"
s = "He said ""hi"""
ExpectShow "doubled quotes in a string literal", Len(s), "Long:12"
ExpectShow "date literal #2024-02-29#", #2024-02-29#, "Date:2024-02-29 00:00:00"
ExpectShow "date literal #1/2/2024 13:05#", #1/2/2024 13:05#, "Date:2024-01-02 13:05:00"
Const K1 = 10, K2 = "ten"
ExpectShow "Const list", K1 & K2, "String:10ten"
TableEnd

ExpectSummary
%>
<!--#include file="includes/footer.asp"-->
