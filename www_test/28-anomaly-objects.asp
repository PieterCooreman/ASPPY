<%@LANGUAGE="VBSCRIPT" CODEPAGE="65001"%>
<%
Option Explicit
%>
<!--#include file="includes/helpers.asp"-->
<!--#include file="includes/expect.asp"-->
<%
' ============================================================================
' 28-anomaly-objects.asp - Anomaly hunt, level 4: classes, Set, Dictionary
' ----------------------------------------------------------------------------
' Object semantics: reference counting (Class_Terminate fires the moment the
' LAST reference goes away, not when Nothing is assigned to one of them),
' default members, Property Let/Set/Get, Me, private members, objects passed
' ByVal (the reference is copied, the object is shared), With blocks, and
' Scripting.Dictionary details: key subtypes, CompareMode, auto-adding reads,
' error numbers.
' Expected values = genuine VBScript 5.8 on IIS.
' ============================================================================
Dim PageTitle : PageTitle = "Anomaly hunt 4 - Objects"
%>
<!--#include file="includes/header.asp"-->
<h1>Anomaly hunt 4 &mdash; classes, Set and Dictionary</h1>
<p class="lead">Expected column = genuine VBScript 5.8 / IIS behaviour (quirks included).</p>
<%
Dim LOG : LOG = ""

Class Tracker
    Public Name
    Private Sub Class_Initialize() : LOG = LOG & "init;" : End Sub
    Private Sub Class_Terminate() : LOG = LOG & "term(" & Name & ");" : End Sub
End Class

Class Counter
    Private m_n
    Private m_secret
    Public Tag
    Private Sub Class_Initialize() : m_n = 0 : m_secret = "s" : End Sub
    Public Default Property Get Value() : Value = m_n : End Property
    Public Property Let Value(ByVal v) : m_n = v : End Property
    Public Function Inc() : m_n = m_n + 1 : Set Inc = Me : End Function
    Public Function Self() : Set Self = Me : End Function
    Private Function Hidden() : Hidden = 1 : End Function
End Class

Class Holder
    Private m_obj
    Private m_list
    Public Property Set Obj(ByVal o) : Set m_obj = o : End Property
    Public Property Get Obj() : Set Obj = m_obj : End Property
    ' Parameterised property
    Public Property Get Item(ByVal i) : Item = m_list(i) : End Property
    Public Property Let Item(ByVal i, ByVal v) : m_list(i) = v : End Property
    Private Sub Class_Initialize() : m_list = Array(0, 0, 0) : End Sub
End Class

Sub SetToNothing(ByVal o)
    Set o = Nothing            ' only the local copy of the reference
End Sub
Sub ReplaceRef(o)
    Set o = New Counter         ' ByRef: replaces the caller's reference
    o.Tag = "replaced"
End Sub
Sub Touch(ByVal o)
    o.Tag = "touched"          ' ByVal object: same object is modified
End Sub

Dim t1, t2, c, c2, h, d, k, s, v, i

TableStart "Lifetime (reference counting)"
LOG = ""
Set t1 = New Tracker : t1.Name = "A"
Set t2 = t1
Set t1 = Nothing
ExpectShow "Set t1 = Nothing while t2 still refers", LOG, "String:init;"
Set t2 = Nothing
ExpectShow "last reference released", LOG, "String:init;term(A);"
LOG = ""
Set t1 = New Tracker : t1.Name = "B"
Set t1 = New Tracker
ExpectShow "re-assigning the variable releases the old object", LOG, "String:init;init;term(B);"
t1.Name = "C"
LOG = ""
Set t1 = Nothing
ExpectShow "explicit Nothing", LOG, "String:term(C);"
LOG = ""
Sub MakeLocal()
    Dim loc : Set loc = New Tracker : loc.Name = "L"
End Sub
MakeLocal
ExpectShow "local object released when the Sub returns", LOG, "String:init;term(L);"
LOG = ""
Set d = CreateObject("Scripting.Dictionary")
Set t1 = New Tracker : t1.Name = "D"
d.Add "x", t1
Set t1 = Nothing
ExpectShow "object kept alive by a Dictionary", LOG, "String:init;"
d.RemoveAll
ExpectShow "released by Dictionary.RemoveAll", LOG, "String:init;term(D);"
TableEnd

TableStart "Default members, properties, Me"
Set c = New Counter
c.Value = 5
ExpectShow "c.Value after Property Let", c.Value, "Integer:5"
ExpectShow "default property: c + 1", c + 1, "Integer:6"
ExpectShow "default property via CStr(c)", CStr(c), "String:5"
c.Inc().Inc().Inc
ExpectShow "fluent chaining Set Inc = Me", c.Value, "Integer:8"
ExpectShow "c.Self() Is c", (c.Self() Is c), "Boolean:True"
v = c
ExpectShow "v = c (no Set) copies the default value", v, "Integer:8"
ExpectShow "TypeName of a class instance", TypeName(c), "String:Counter"
ExpectShow "uninitialised public field", c.Tag, "Empty"
On Error Resume Next
v = c.m_secret
ExpectErr "reading a Private field from outside", 438
v = c.Hidden()
ExpectErr "calling a Private method from outside", 438
v = c.NoSuchThing
ExpectErr "unknown member", 438
Set c2 = Nothing
v = c2.Value
ExpectErr "member access on Nothing", 424
Set v = 5
ExpectErr "Set v = 5 (Set with a non-object)", 424
v = 5
v = v.Value
ExpectErr "member access on an Integer (v = 5 : v.Value)", 424
s = "text"
s = s.Length
ExpectErr "member access on a String", 424
On Error GoTo 0
Set h = New Holder
Set h.Obj = c
ExpectShow "Property Set / Get round trip", (h.Obj Is c), "Boolean:True"
h.Item(1) = "mid"
ExpectShow "parameterised Property Let/Get", h.Item(1), "String:mid"
On Error Resume Next
h.Obj = c
' IIS raises an error here (there is no Property Let Obj); the exact number
' is not asserted, only that the assignment does not silently succeed.
ExpectShow "assigning without Set to a Property Set-only property raises an error", (Err.Number <> 0), "Boolean:True"
Err.Clear
On Error GoTo 0
TableEnd

TableStart "Passing objects"
Set c = New Counter
Touch c
ExpectShow "ByVal object is shared", c.Tag, "String:touched"
SetToNothing c
ExpectShow "Set o = Nothing on a ByVal copy leaves caller intact", IsObject(c) And Not (c Is Nothing), "Boolean:True"
Set c2 = c
ReplaceRef c
ExpectShow "ByRef object replaced", c.Tag, "String:replaced"
ExpectShow "old object is still referenced by c2", c2.Tag, "String:touched"
ExpectShow "Nothing Is Nothing", (Nothing Is Nothing), "Boolean:True"
TableEnd

TableStart "With blocks"
Set c = New Counter
With c
    .Value = 1
    .Tag = "w"
    With New Counter
        .Value = 99
        c.Tag = c.Tag & .Value
    End With
    .Value = .Value + 1
    For i = 1 To 3
        If i Mod 2 = 1 Then .Inc
    Next
End With
ExpectShow "nested With: outer restored after inner End With", c.Value, "Integer:4"
ExpectShow "inner With target", c.Tag, "String:w99"
Set d = CreateObject("Scripting.Dictionary")
With d
    .Add "a", 1
    s = ""
    Do While .Count < 3
        .Add "k" & .Count, .Count
    Loop
    Select Case .Count
        Case 3 : .Item("sel") = "ok"
    End Select
End With
ExpectShow "With + Do While + Select", d("sel"), "String:ok"
ExpectShow "keys added in the Do loop", Join(d.Keys, ","), "String:a,k1,k2,sel"
TableEnd

TableStart "Scripting.Dictionary"
Set d = CreateObject("Scripting.Dictionary")
d.Add "Key", 1
ExpectShow "keys are case-sensitive by default", d.Exists("key"), "Boolean:False"
d.Add 1, "int one"
ExpectShow "key 1 (Integer) and ""1"" (String) differ", d.Exists("1"), "Boolean:False"
ExpectShow "key 1 found as 1", d.Exists(1), "Boolean:True"
ExpectShow "reading a missing key returns Empty", d("missing"), "Empty"
ExpectShow "...and silently ADDS it", d.Exists("missing"), "Boolean:True"
ExpectShow "Count includes the auto-added key", d.Count, "Long:3"
On Error Resume Next
d.Add "Key", 2
ExpectErr "Add duplicate key", 457
d.Remove "nope"
ExpectErr "Remove missing key", 32811
d.CompareMode = 1
ExpectErr "CompareMode on a non-empty Dictionary", 5
On Error GoTo 0
d.Key("Key") = "Renamed"
ExpectShow "d.Key(old) = new renames", d.Exists("Renamed") And Not d.Exists("Key"), "Boolean:True"
ExpectShow "renamed key keeps its position", d.Keys()(0), "String:Renamed"
d.Item("new") = "via Item"
ExpectShow "assigning a missing Item adds it", d("new"), "String:via Item"
Set d = CreateObject("Scripting.Dictionary")
d.CompareMode = vbTextCompare
d.Add "Abc", 1
ExpectShow "TextCompare: Exists(""ABC"")", d.Exists("ABC"), "Boolean:True"
ExpectShow "TextCompare keeps original key spelling", d.Keys()(0), "String:Abc"
ExpectShow "Items() returns an array", Show(d.Items()), "String:Array(0)"
ExpectShow "TypeName(Dictionary)", TypeName(d), "String:Dictionary"
Set d = CreateObject("Scripting.Dictionary")
d.Add "o", New Counter
d("o").Value = 7
ExpectShow "property set through d(key).Prop", d("o").Value, "Integer:7"
d("arr") = Array(1, 2, 3)
s = ""
ExpectShow "array stored in a Dictionary: d(""arr"")(2)", d("arr")(2), "Integer:3"
For Each k In d
    s = s & k & ";"
Next
ExpectShow "For Each over a Dictionary yields keys", s, "String:o;arr;"
TableEnd

ExpectSummary
%>
<!--#include file="includes/footer.asp"-->
