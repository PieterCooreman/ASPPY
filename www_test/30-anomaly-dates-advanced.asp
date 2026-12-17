<%@LANGUAGE="VBSCRIPT" CODEPAGE="65001"%>
<%
Option Explicit
%>
<!--#include file="includes/helpers.asp"-->
<!--#include file="includes/expect.asp"-->
<%
' ============================================================================
' 30-anomaly-dates-advanced.asp - Anomaly hunt, level 6: dates and stress
' ----------------------------------------------------------------------------
' Date arithmetic (a Date is a Double counted from 30 Dec 1899; negative
' values count days backwards but the time fraction stays POSITIVE), the
' month clamp of DateAdd, DateSerial/TimeSerial overflow rolling into the
' next unit, DateDiff counting boundaries instead of elapsed time, and a few
' larger workloads: long string building, deep loops, big arrays.
' Dates are compared through Year/Month/Day/... (see Show) so the server's
' regional date format does not matter.
' Expected values = genuine VBScript 5.8 on IIS.
' ============================================================================
Dim PageTitle : PageTitle = "Anomaly hunt 6 - Dates & stress"
%>
<!--#include file="includes/header.asp"-->
<h1>Anomaly hunt 6 &mdash; dates and heavier workloads</h1>
<p class="lead">Expected column = genuine VBScript 5.8 / IIS behaviour (quirks included).</p>
<%
TableStart "Date arithmetic"
ExpectEval "DateSerial(2024, 2, 30)", "Date:2024-03-01 00:00:00"
ExpectEval "DateSerial(2024, 0, 1)", "Date:2023-12-01 00:00:00"
ExpectEval "DateSerial(2024, 13, 1)", "Date:2025-01-01 00:00:00"
ExpectEval "DateSerial(2024, 3, 0)", "Date:2024-02-29 00:00:00"
ExpectEval "DateSerial(24, 1, 1)", "Date:2024-01-01 00:00:00"
ExpectEval "DateSerial(99, 1, 1)", "Date:1999-01-01 00:00:00"
ExpectEval "TimeSerial(12, 90, 0)", "Date:1899-12-30 13:30:00"
ExpectEval "DateAdd(""m"", 1, #2024-01-31#)", "Date:2024-02-29 00:00:00"
ExpectEval "DateAdd(""m"", -1, #2024-03-31#)", "Date:2024-02-29 00:00:00"
ExpectEval "DateAdd(""yyyy"", 1, #2024-02-29#)", "Date:2025-02-28 00:00:00"
ExpectEval "DateAdd(""d"", 1, #2024-12-31#)", "Date:2025-01-01 00:00:00"
ExpectEval "DateAdd(""h"", 25, #2024-01-01#)", "Date:2024-01-02 01:00:00"
ExpectEval "DateAdd(""q"", 1, #2024-11-30#)", "Date:2025-02-28 00:00:00"
ExpectEval "DateAdd(""ww"", 1, #2024-01-01#)", "Date:2024-01-08 00:00:00"
ExpectEval "DateAdd(""x"", 1, #2024-01-01#)", "ERR 5"
ExpectEval "DateDiff(""yyyy"", #2023-12-31#, #2024-01-01#)", "Long:1"
ExpectEval "DateDiff(""m"", #2024-01-31#, #2024-02-01#)", "Long:1"
ExpectEval "DateDiff(""d"", #2024-01-01 23:59#, #2024-01-02 00:01#)", "Long:1"
ExpectEval "DateDiff(""h"", #2024-01-01 10:59#, #2024-01-01 11:00#)", "Long:1"
ExpectEval "DateDiff(""d"", #2024-03-01#, #2024-02-01#)", "Long:-29"
ExpectEval "DateDiff(""ww"", #2024-01-01#, #2024-01-15#)", "Long:2"
ExpectEval "DateDiff(""w"", #2024-01-01#, #2024-01-15#)", "Long:2"
ExpectEval "DateDiff(""s"", #2024-01-01#, #2024-01-02#)", "Long:86400"
ExpectEval "Weekday(#2024-01-01#)", "Integer:2"
ExpectEval "Weekday(#2024-01-01#, vbMonday)", "Integer:1"
ExpectEval "DatePart(""y"", #2024-12-31#)", "Integer:366"
ExpectEval "DatePart(""q"", #2024-08-15#)", "Integer:3"
ExpectEval "DatePart(""ww"", #2024-12-31#)", "Integer:53"
ExpectEval "Year(0)", "Integer:1899"
ExpectEval "Day(1)", "Integer:31"
ExpectEval "CDbl(#2000-01-01#)", "Double:36526"
ExpectEval "CDbl(#12:00:00 PM#)", "Double:0.5"
ExpectEval "CDate(-1.5)", "Date:1899-12-29 12:00:00"
ExpectEval "CDate(36526.25)", "Date:2000-01-01 06:00:00"
ExpectEval "#2024-01-01# + 1", "Date:2024-01-02 00:00:00"
ExpectEval "#2024-01-02# - #2024-01-01#", "Double:1"
ExpectEval "#2024-01-01# + #12:00#", "Date:2024-01-01 12:00:00"
ExpectEval "#2024-01-01# < #2024-01-02#", "Boolean:True"
ExpectEval "IsDate(""2024-02-30"")", "Boolean:False"
ExpectEval "IsDate(""2024-02-29"")", "Boolean:True"
ExpectEval "IsDate(Empty)", "Boolean:False"
ExpectEval "CDate(""2024-02-29 13:14:15"")", "Date:2024-02-29 13:14:15"
ExpectEval "Hour(0.75)", "Integer:18"
ExpectEval "Minute(""13:14:15"")", "Integer:14"
ExpectEval "MonthName(2, True) <> """"", "Boolean:True"
ExpectEval "MonthName(13)", "ERR 5"
ExpectEval "TypeName(Now - 1)", "String:Date"
ExpectEval "TypeName(Date)", "String:Date"
ExpectEval "Timer >= 0 And Timer < 86400", "Boolean:True"
ExpectEval "Int(#2024-01-01 18:00#)", "Date:2024-01-01 00:00:00"
TableEnd

TableStart "Heavier workloads"
Dim i, j, s, arr, t0, total, sb
s = ""
For i = 1 To 20000
    s = s & "x"
Next
ExpectShow "20,000 string concatenations", Len(s), "Long:20000"
ReDim arr(99999)
For i = 0 To 99999
    arr(i) = i
Next
total = 0
For Each j In arr
    total = total + j
Next
ExpectShow "sum over a 100,000-element array (exceeds Long, so Double)", total, "Double:4999950000"
total = 0
For i = 1 To 300
    For j = 1 To 300
        total = total + 1
    Next
Next
ExpectShow "nested loops 300 x 300", total, "Long:90000"
ExpectShow "Join of 100,000 elements", Len(Join(arr, "")), "Long:488890"
Set sb = New StringBuilder
For i = 1 To 5000
    sb.Append "ab"
Next
ExpectShow "helpers.asp StringBuilder with 5,000 parts", Len(sb.ToString()), "Long:10000"
s = String(100000, "a")
s = Replace(s, "a", "bc")
ExpectShow "Replace on a 100,000-char string", Len(s), "Long:200000"
ExpectShow "Split of a 100,000-char string", UBound(Split(String(99999, ","), ",")), "Long:99999"
TableEnd

ExpectSummary
%>
<!--#include file="includes/footer.asp"-->
