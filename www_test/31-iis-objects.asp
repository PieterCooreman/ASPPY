<%@LANGUAGE="VBSCRIPT" CODEPAGE="65001"%>
<%
Option Explicit
%>
<!--#include file="includes/helpers.asp"-->
<!--#include file="includes/expect.asp"-->
<%
' ============================================================================
' 31-iis-objects.asp - IIS parity of the built-in objects
' ----------------------------------------------------------------------------
' Recordset, Request, Session, Server, RegExp and FileSystemObject behaviour
' measured on IIS 10 (VBScript 5.8). Rows marked "ADO docs" follow the ADO
' documentation instead. The recordset is an in-memory one, so the page
' itself runs on IIS too; the SQLite part is skipped there.
' Request by position needs parameters: open this page with
'   ?b=1&a=2&B=3
' ============================================================================
Dim PageTitle : PageTitle = "IIS parity of the built-in objects"
%>
<!--#include file="includes/header.asp"-->
<h1>IIS parity of the built-in objects</h1>
<p class="lead">Expected column = measured on IIS 10.</p>
<%
Dim rs, f, x, i, s, fso, ts, re, m, conn

' Runs one statement and returns Err.Number.
Function ErrOf(ByVal sCode)
    On Error Resume Next
    Execute sCode
    ErrOf = CLng(Err.Number)
    Err.Clear
End Function

Function NewRs()
    Dim r
    Set r = Server.CreateObject("ADODB.Recordset")
    r.Fields.Append "qty", 3, 4, 32
    r.Fields.Append "s", 200, 50, 32
    r.CursorLocation = 3
    r.Open
    For i = 1 To 5
        r.AddNew
        r("qty").Value = i
        r("s").Value = "row" & i
        r.Update
    Next
    r.MoveFirst
    Set NewRs = r
End Function

TableStart "Recordset"
Set rs = NewRs()
ExpectShow "AddNew + rs(""s"").Value = ... is stored", rs("s").Value, "String:row1"
ExpectShow "RecordCount", CLng(rs.RecordCount), "Long:5"
rs("s").Value = "changed"
ExpectShow "an edit reads back before Update", rs("s").Value, "String:changed"
rs.MoveNext
ExpectShow "... and does not move to the next row", rs("s").Value, "String:row2"
rs.MoveFirst
ExpectShow "... but is saved by the move", rs("s").Value, "String:changed"
Set f = rs("s")
f.Value = "via field"
ExpectShow "Set f = rs(""s"") : f.Value = ...", rs("s").Value, "String:via field"
ExpectShow "TypeName(f)", TypeName(f), "String:Field"
rs.PageSize = 2
ExpectShow "PageCount", CLng(rs.PageCount), "Long:3"
rs.AbsolutePage = 2
ExpectShow "AbsolutePage = 2", CLng(rs("qty").Value), "Long:3"
rs.Filter = "s LIKE 'row*'"
ExpectShow "Filter with LIKE", CLng(rs.RecordCount), "Long:4"
rs.Filter = ""
rs.Sort = "qty DESC"
ExpectShow "Sort DESC", CLng(rs("qty").Value), "Long:5"
rs.Sort = ""
ExpectShow "unknown field", ErrOf("x = rs(""nofield"")"), "Long:3265"
rs.MoveLast : rs.MoveNext
ExpectShow "reading a field at EOF", ErrOf("x = rs(""s"")"), "Long:3021"
rs.MoveFirst
i = 0
Do While Not rs.EOF
    rs.Delete
    rs.MoveNext
    i = i + 1
Loop
ExpectShow "Delete + MoveNext visits every row (ADO docs)", CLng(i), "Long:5"
rs.Close
TableEnd

' ---- SQLite: what a database-backed recordset adds ----
Set fso = Server.CreateObject("Scripting.FileSystemObject")
Dim dbPath, haveDb
dbPath = Server.MapPath("_iis_objects.db")
haveDb = False
On Error Resume Next
Set conn = Server.CreateObject("ADODB.Connection")
conn.Open "Provider=SQLite;Data Source=" & dbPath
haveDb = (Err.Number = 0)
Err.Clear
On Error GoTo 0
If haveDb Then
    conn.Execute "DROP TABLE IF EXISTS t"
    conn.Execute "CREATE TABLE t (id INTEGER PRIMARY KEY, qty INTEGER, s TEXT)"
    TableStart "Recordset on SQLite"
    Set rs = Server.CreateObject("ADODB.Recordset")
    rs.Open "SELECT * FROM t", conn, 1, 3
    rs.AddNew
    rs("qty").Value = 7
    rs("s").Value = "stored"
    rs.Update
    rs.Close
    conn.Execute "INSERT INTO t (qty, s) VALUES (NULL, 'null qty')"
    conn.Execute "INSERT INTO t (qty, s) VALUES (3, 'three')"
    Set rs = conn.Execute("SELECT s FROM t WHERE id = 1")
    ExpectShow "rs(""s"").Value after AddNew reaches the table", rs("s").Value, "String:stored"
    rs.Close

    Set rs = Server.CreateObject("ADODB.Recordset")
    rs.CursorLocation = 3
    rs.Open "SELECT * FROM t", conn
    ExpectShow "RecordCount with CursorLocation = 3 (ADO docs)", CLng(rs.RecordCount), "Long:3"
    rs.Sort = "qty"
    ExpectShow "Sort puts NULL first (ADO docs)", rs("s").Value, "String:null qty"
    rs.Close

    Set rs = Server.CreateObject("ADODB.Recordset")
    rs.Open "SELECT * FROM t", conn, 1, 3
    Do While Not rs.EOF
        rs.Delete
        rs.MoveNext
    Loop
    rs.Close
    Set rs = conn.Execute("SELECT COUNT(*) AS n FROM t")
    ExpectShow "the delete loop empties the table (ADO docs)", CLng(rs("n").Value), "Long:0"
    rs.Close
    conn.Close
    TableEnd
    On Error Resume Next
    fso.DeleteFile dbPath
    fso.DeleteFile dbPath & "-wal"
    fso.DeleteFile dbPath & "-shm"
    Err.Clear
    On Error GoTo 0
End If

TableStart "Request"
Set x = Request.QueryString("nope")
ExpectShow "Set x = Request.QueryString(""nope"")", TypeName(x), "String:IStringList"
ExpectShow "x Is Nothing", (x Is Nothing), "Boolean:False"
ExpectShow "missing key: Count", CLng(x.Count), "Long:0"
ExpectShow "position out of range", ErrOf("x = Request.Form(99)"), "Long:-2147467259"
ExpectShow "unknown server variable is Empty", IsEmpty(Request.ServerVariables("NOPE_X")), "Boolean:True"
ExpectShow "AUTH_USER exists, without a value", CLng(Request.ServerVariables("AUTH_USER").Count), "Long:1"
If Request.QueryString.Count = 2 And Request.QueryString("a") = "2" Then
    s = ""
    For i = 1 To Request.QueryString.Count
        s = s & Request.QueryString.Key(i) & "=" & Request.QueryString(i) & ";"
    Next
    ExpectShow "?b=1&a=2&B=3 by position", s, "String:b=1, 3;a=2;"
End If
TableEnd

TableStart "Session and Application"
Session.Contents.RemoveAll
Session("Zz") = 1 : Session("Aa") = 2
s = ""
For Each x In Session.Contents : s = s & x & ";" : Next
ExpectShow "names keep their spelling", s, "String:Zz;Aa;"
ExpectShow "Session.Contents(2)", CLng(Session.Contents(2)), "Long:2"
ExpectShow "Session.Contents.Key(1)", Session.Contents.Key(1), "String:Zz"
Session.Contents.Remove 1
ExpectShow "Session.Contents.Remove 1", IsEmpty(Session("zz")), "Boolean:True"
Session.Contents.RemoveAll
TableEnd

TableStart "Server"
ExpectShow "HTMLEncode above ASCII", Server.HTMLEncode(ChrW(233) & ChrW(8364) & "<"), "String:&#233;&#8364;&lt;"
ExpectShow "HTMLEncode of a surrogate pair", Server.HTMLEncode(ChrW(&HD83D) & ChrW(&HDE00)), "String:&#128512;"
ExpectShow "URLEncode punctuation", Server.URLEncode("a.b-c_d~e f"), "String:a%2Eb%2Dc%5Fd%7Ee+f"
ExpectShow "URLEncode of a surrogate pair", Server.URLEncode(ChrW(&HD83D) & ChrW(&HDE00)), "String:%F0%9F%98%80"
ExpectShow "URLPathEncode", Server.URLPathEncode("a b/c.d?x=1 2"), "String:a%20b/c.d?x=1%202"
ExpectShow "CreateObject, unknown ProgID", ErrOf("Set x = CreateObject(""No.Such.Thing"")"), "Long:429"
ExpectShow "Server.CreateObject, unknown ProgID", ErrOf("Set x = Server.CreateObject(""No.Such.Thing"")"), "Long:-2147221005"
TableEnd

Function Rx(ByVal sPattern, ByVal sText, ByVal bMulti)
    Dim r
    Set r = New RegExp
    r.Pattern = sPattern
    r.MultiLine = bMulti
    Rx = r.Test(sText)
End Function

TableStart "RegExp"
Set re = New RegExp
re.Pattern = "b+"
Set m = re.Execute("abbc")
ExpectShow "matches(0) & ""!""", m(0) & "!", "String:bb!"
x = m(0)
ExpectShow "x = matches(0)", x, "String:bb"
ExpectShow "^[0-9]+$ on ""12"" & vbLf", Rx("^[0-9]+$", "12" & vbLf, False), "Boolean:False"
ExpectShow "a$ with MultiLine before vbCrLf", Rx("a$", "a" & vbCrLf & "b", True), "Boolean:True"
ExpectShow "\w on e acute", Rx("\w", ChrW(233), False), "Boolean:False"
ExpectShow "\d on an Arabic digit", Rx("\d", ChrW(1632), False), "Boolean:False"
ExpectShow "\s on a no-break space", Rx("\s", ChrW(160), False), "Boolean:False"
ExpectShow "\bb after e acute", Rx("\bb", ChrW(233) & "b", False), "Boolean:True"
TableEnd

TableStart "FileSystemObject"
Dim missing, missingDir
missing = Server.MapPath("_no_such_file.txt")
missingDir = Server.MapPath("_no_such_dir")
ExpectShow "OpenTextFile, no file", ErrOf("Set x = fso.OpenTextFile(missing)"), "Long:53"
ExpectShow "OpenTextFile, no folder", ErrOf("Set x = fso.OpenTextFile(missingDir & ""/x.txt"")"), "Long:76"
ExpectShow "GetFile", ErrOf("Set x = fso.GetFile(missing)"), "Long:53"
ExpectShow "GetFolder", ErrOf("Set x = fso.GetFolder(missingDir)"), "Long:76"
ExpectShow "DeleteFile", ErrOf("fso.DeleteFile missing"), "Long:53"
ExpectShow "DeleteFolder", ErrOf("fso.DeleteFolder missingDir"), "Long:76"
Set ts = fso.OpenTextFile(Server.MapPath("31-iis-objects.asp"))
s = ts.ReadAll
ExpectShow "ReadLine past the end", ErrOf("x = ts.ReadLine"), "Long:62"
ts.Close
ExpectShow "GetExtensionName("".htaccess"")", fso.GetExtensionName(".htaccess"), "String:htaccess"
ExpectShow "GetBaseName("".htaccess"")", fso.GetBaseName(".htaccess"), "String:"
ExpectShow "GetExtensionName(""a.t-x"")", fso.GetExtensionName("a.t-x"), "String:t-x"
TableEnd

ExpectSummary
%>
<!--#include file="includes/footer.asp"-->
