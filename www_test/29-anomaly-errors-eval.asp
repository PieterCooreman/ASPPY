<%@LANGUAGE="VBSCRIPT" CODEPAGE="65001"%>
<%
Option Explicit
%>
<!--#include file="includes/helpers.asp"-->
<!--#include file="includes/expect.asp"-->
<%
' ============================================================================
' 29-anomaly-errors-eval.asp - Anomaly hunt, level 5: error flow, Eval, GetRef
' ----------------------------------------------------------------------------
' How errors travel: On Error Resume Next continues with the NEXT statement -
' which, after a failing If condition, is the first statement INSIDE the Then
' branch (a classic VBScript trap). An error in a called procedure without
' its own handler aborts the rest of that procedure and surfaces in the
' caller. Plus the dynamic features: Eval treats '=' as a comparison,
' Execute as an assignment, Execute inside a procedure sees local variables,
' ExecuteGlobal defines new procedures at runtime, GetRef returns a callable.
' Expected values = genuine VBScript 5.8 on IIS. Err.Description is not
' compared (IIS localises it).
' ============================================================================
Dim PageTitle : PageTitle = "Anomaly hunt 5 - Errors, Eval, GetRef"
%>
<!--#include file="includes/header.asp"-->
<h1>Anomaly hunt 5 &mdash; error flow, Eval/Execute and GetRef</h1>
<p class="lead">Expected column = genuine VBScript 5.8 / IIS behaviour (quirks included).</p>
<%
Dim x, y, s, f, n, TRACE

Sub Failing()
    TRACE = TRACE & "a"
    x = 1 / 0
    TRACE = TRACE & "b"        ' never reached: no handler in this Sub
End Sub
Sub Outer()
    TRACE = TRACE & "o1"
    Failing
    TRACE = TRACE & "o2"       ' skipped too: the error unwinds to the caller
End Sub
Sub OwnHandler()
    On Error Resume Next
    x = 1 / 0
    TRACE = TRACE & "h" & Err.Number
End Sub
Function Twice(ByVal v)
    Twice = v * 2
End Function
Function LocalExecute()
    Dim q : q = 1
    Execute "q = q + 41"
    LocalExecute = q
End Function
Function LocalEval()
    Dim q : q = 20
    LocalEval = Eval("q + 1")
End Function
Sub Collect(ByVal item)
    TRACE = TRACE & item & ";"
End Sub
Sub ForEachCall(ByVal arr, ByVal fn)
    Dim e
    For Each e In arr
        fn e
    Next
End Sub

TableStart "On Error Resume Next flow"
On Error Resume Next
s = "none"
If 1 / 0 = 5 Then
    s = "entered Then"
Else
    s = "entered Else"
End If
ExpectShow "error in If condition: execution continues INSIDE Then", s, "String:entered Then"
Err.Clear
s = "none"
If 1 / 0 = 5 Then s = "single-line Then"
ExpectShow "single-line If with failing condition", s, "String:single-line Then"
Err.Clear
s = ""
For n = 1 To 3
    s = s & n
    x = 1 / 0
Next
ExpectShow "loop keeps running after each error", s, "String:123"
Err.Clear
TRACE = ""
Outer
ExpectShow "error unwinds out of Failing AND Outer", TRACE, "String:o1a"
ExpectErr "caller sees the error raised two levels down", 11
TRACE = ""
OwnHandler
ExpectShow "procedure with its own handler", TRACE, "String:h11"
x = 1 / 0
On Error Resume Next
ExpectErr "a new On Error Resume Next clears Err", 0
Err.Raise 1000, "MySource", "My description"
ExpectShow "Err.Raise custom: Source", Err.Source, "String:MySource"
ExpectShow "Err.Raise custom: Description", Err.Description, "String:My description"
ExpectErr "Err.Raise custom: Number", 1000
Err.Raise vbObjectError + 513
ExpectErr "Err.Raise vbObjectError + 513", -2147220991
x = UndefinedFunctionName(1)
ExpectErr "calling an undefined function (Option Explicit: Variable is undefined)", 500
x = Twice(1, 2)
ExpectErr "too many arguments", 450
x = Twice()
ExpectErr "too few arguments", 450
x = Array(1)(5)
ExpectErr "index out of range on a temporary array", 9
x = CLng("abc")
ExpectErr "CLng(""abc"")", 13
Err.Raise 13
ExpectShow "Err.Raise 13 sets a description", (Len(Err.Description) > 0), "Boolean:True"
Err.Clear
ExpectShow "Err.Clear resets Description", Err.Description, "String:"
Err.Raise 6
y = Err
ExpectShow "Err's default property is Number", y, "Long:6"
Err.Clear
On Error GoTo 0
TableEnd

TableStart "Eval and Execute"
x = 1
ExpectShow "Eval(""x = 5"") compares", Eval("x = 5"), "Boolean:False"
ExpectShow "...x unchanged", x, "Integer:1"
Execute "x = 5"
ExpectShow "Execute ""x = 5"" assigns", x, "Integer:5"
ExpectShow "Execute inside a Function sees locals", LocalExecute(), "Integer:42"
ExpectShow "Eval inside a Function sees locals", LocalEval(), "Integer:21"
Execute "s = ""a"" : s = s & ""b"""
ExpectShow "Execute with ':' separated statements", s, "String:ab"
Execute "If x = 5 Then" & vbCrLf & "s = ""multi""" & vbCrLf & "End If"
ExpectShow "Execute multi-line block", s, "String:multi"
ExecuteGlobal "Function DynTriple(a)" & vbCrLf & "DynTriple = a * 3" & vbCrLf & "End Function"
ExpectShow "function created by ExecuteGlobal, via Eval", Eval("DynTriple(4)"), "Integer:12"
ExpectShow "function created by ExecuteGlobal, direct call", DynTriple(5), "Integer:15"
ExecuteGlobal "Class DynClass : Public V : End Class"
Set f = Eval("New DynClass")
f.V = "dyn"
ExpectShow "class created by ExecuteGlobal", f.V, "String:dyn"
On Error Resume Next
Execute "x = (1 +"
ExpectShow "syntax error inside Execute is trappable", (Err.Number <> 0), "Boolean:True"
Err.Clear
x = Eval("1 / 0")
ExpectErr "runtime error inside Eval propagates", 11
On Error GoTo 0
TableEnd

TableStart "GetRef"
Set f = GetRef("Twice")
ExpectShow "GetRef(""Twice"")(21)", f(21), "Integer:42"
ExpectShow "TypeName(GetRef(...))", TypeName(f), "String:Object"
TRACE = ""
ForEachCall Array("a", "b", "c"), GetRef("Collect")
ExpectShow "GetRef passed as a callback to a Sub", TRACE, "String:a;b;c;"
On Error Resume Next
Set f = GetRef("NoSuchProc")
ExpectErr "GetRef of an unknown name", 5
On Error GoTo 0
TableEnd

ExpectSummary
%>
<!--#include file="includes/footer.asp"-->
