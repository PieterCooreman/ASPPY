<%
' ============================================================================
' expect.asp - Tiny assertion library for the anomaly-hunting pages (25-30)
' ----------------------------------------------------------------------------
' Include AFTER helpers.asp. Every assertion prints one table row with
' PASS/FAIL and bumps the PASSED / FAILED counters. Call ExpectSummary at the
' end of the page: when anything failed it sets HTTP status 500, so
'   python asppycheck.py www_test
' reports the page as failing.
'
' Values are compared through Show(), a locale-neutral "TypeName:value"
' rendering. That matters: on a Dutch IIS server CStr(True) is "Waar" and
' CStr(1.5) is "1,5", so comparing raw CStr() output would make the expected
' values depend on the server's regional settings.
'
' Expected values on these pages describe what genuine VBScript 5.8 on IIS
' does - including its famous quirks. A FAIL means ASPPY deviates from IIS,
' not that VBScript is "wrong".
' ============================================================================
Dim PASSED, FAILED, FAILLIST, FIRSTFAIL
PASSED = 0 : FAILED = 0 : FAILLIST = "" : FIRSTFAIL = ""

' Locale-neutral rendering of any Variant, including its subtype.
Function Show(ByRef v)
    Dim t
    If IsObject(v) Then
        If v Is Nothing Then Show = "Nothing" Else Show = "Object:" & TypeName(v)
        Exit Function
    End If
    If IsArray(v) Then
        Show = "Array(" & UBound(v) & ")"
        Exit Function
    End If
    t = TypeName(v)
    Select Case t
        Case "Empty", "Null"
            Show = t
        Case "Boolean"
            If v Then Show = "Boolean:True" Else Show = "Boolean:False"
        Case "Date"
            Show = "Date:" & Year(v) & "-" & Right("0" & Month(v), 2) & "-" & _
                   Right("0" & Day(v), 2) & " " & Right("0" & Hour(v), 2) & ":" & _
                   Right("0" & Minute(v), 2) & ":" & Right("0" & Second(v), 2)
        Case "Integer", "Long", "Byte", "Double", "Single", "Currency"
            Show = t & ":" & Replace(CStr(v), ",", ".")
        Case Else
            Show = t & ":" & CStr(v)
    End Select
End Function

' Evaluate an expression string; return Show() of the result, or "ERR n".
Function Ev(ByVal sExpr)
    Dim r
    On Error Resume Next
    r = Eval(sExpr)
    If Err.Number <> 0 Then
        Ev = "ERR " & Err.Number
        Err.Clear
    Else
        Ev = Show(r)
    End If
    On Error GoTo 0
End Function

Sub ReportRow(ByVal sLabel, ByVal sExpected, ByVal sActual, ByVal ok)
    If ok Then
        PASSED = PASSED + 1
    Else
        FAILED = FAILED + 1
        If FIRSTFAIL = "" Then FIRSTFAIL = sLabel
        FAILLIST = FAILLIST & "<li>" & HtmlEncode(sLabel) & " &mdash; expected <code>" & _
                   HtmlEncode(sExpected) & "</code>, got <code>" & HtmlEncode(sActual) & "</code></li>"
    End If
    WriteLine "<tr><th scope=""row""><code>" & HtmlEncode(sLabel) & "</code></th><td>" & _
              HtmlEncode(sExpected) & "</td><td>" & HtmlEncode(sActual) & _
              "</td><td class=""" & IIf(ok, "ok", "err") & """>" & _
              IIf(ok, "PASS", "FAIL") & "</td></tr>"
End Sub

' Expression given as a string, evaluated with Eval. sExpected is in Show()
' format ("Double:3", "String:12", "Null", "ERR 13", ...).
Sub ExpectEval(ByVal sExpr, ByVal sExpected)
    Dim a : a = Ev(sExpr)
    ReportRow sExpr, sExpected, a, (a = sExpected)
End Sub

' A value that was already computed by the page (no Eval involved).
Sub ExpectShow(ByVal sLabel, ByRef vActual, ByVal sExpected)
    Dim a : a = Show(vActual)
    ReportRow sLabel, sExpected, a, (a = sExpected)
End Sub

' Assert Err.Number right after a guarded statement, then clear Err.
Sub ExpectErr(ByVal sLabel, ByVal nExpected)
    Dim n : n = Err.Number
    ReportRow sLabel, "ERR " & nExpected, "ERR " & n, (n = nExpected)
    Err.Clear
End Sub

Sub TableStart(ByVal sTitle)
    WriteLine "<h2>" & HtmlEncode(sTitle) & "</h2>"
    WriteLine "<table><thead><tr><th>Test</th><th>IIS / VBScript</th><th>ASPPY</th><th></th></tr></thead><tbody>"
End Sub

Sub TableEnd()
    WriteLine "</tbody></table>"
End Sub

Sub ExpectSummary()
    WriteLine "<h2>Summary</h2>"
    ' Plain-text paragraphs on purpose: asppycheck prints the 2nd and 3rd
    ' <p> of a failing page as its one-line error summary.
    WriteLine "<p>Anomaly check</p>"
    WriteLine "<p>" & PASSED & " passed, " & FAILED & " failed</p>"
    If FAILED > 0 Then
        WriteLine "<p>first FAIL: " & HtmlEncode(FIRSTFAIL) & "</p>"
        WriteLine "<ul class=""faillist"">" & FAILLIST & "</ul>"
        Response.Status = "500 Internal Server Error"
    End If
End Sub
%>
