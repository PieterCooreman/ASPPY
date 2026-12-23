"""Cover for the four defects PieterCooreman found while reviewing the engine.

Each test renders a page that asserts one behaviour twice - once from JScript
and, where the two engines differ, once from VBScript - so a future change
cannot fix one side by breaking the other:

1. ``rs("f").Value`` must work from JScript (the item is the ADO Field, not
   the bare value).  ``rs.Fields("f").Value`` does the same thing.
2. A NULL column must read as ``null``: ``rs("n").Value === null`` and
   ``rs.Fields("n").Value === null`` (it used to hand back a native function).
3. ``Request.QueryString(key)`` is an ``IStringList``: ``.Count`` and the
   1-based ``.Item(i)`` work, and a missing key is ``undefined`` (Empty).
4. ``Option Explicit`` is only legal as the first statement of a page -
   including after a ``<%= %>`` block, and in the second ``<%%>`` block.

Run:  python -m unittest discover -s tests -t .
"""

import os
import shutil
import sys
import tempfile
import textwrap
import unittest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from ASPPY.cli import render_file  # noqa: E402

_JSCRIPT = '<%@ LANGUAGE="JScript" %>\n'


class _Docroot:
    """A throwaway docroot with the pages a test needs."""

    def __init__(self):
        self.path = tempfile.mkdtemp(prefix="asppy-review-")

    def page(self, name, source):
        target = os.path.join(self.path, name)
        with open(target, "w", encoding="utf-8", newline="\n") as fh:
            fh.write(textwrap.dedent(source))
        return target

    def render(self, name, **kwargs):
        res = render_file(os.path.join(self.path, name), docroot=self.path, **kwargs)
        return res.status_code, res.body.decode("utf-8", "replace").replace("\r\n", "\n")

    def close(self):
        # SQLite may still hold the .db file open for a moment on Windows.
        shutil.rmtree(self.path, ignore_errors=True)

    def __enter__(self):
        return self

    def __exit__(self, *exc):
        self.close()


# The ADO setup every recordset test starts with: one row, one NULL column.
_ADO_SETUP = """
var fso = Server.CreateObject("Scripting.FileSystemObject");
var db = Server.MapPath("review.db");
try { if (fso.FileExists(db)) { fso.DeleteFile(db); } } catch (e) {}
var conn = Server.CreateObject("ADODB.Connection");
conn.Open("Provider=SQLite;Data Source=" + db);
conn.Execute("CREATE TABLE t (name TEXT, qty INTEGER, note TEXT)");
conn.Execute("INSERT INTO t (name, qty, note) VALUES ('alpha', 3, NULL)");
var rs = conn.Execute("SELECT name, qty, note FROM t");
"""


class TestRecordsetFromJScript(unittest.TestCase):
    """Defect 1 and 2: the ADO Field object, including NULL columns."""

    def test_field_object_from_item(self):
        source = _JSCRIPT + """\
        <%
        """ + _ADO_SETUP + """
        Response.Write(rs("name").Value + "|");
        Response.Write(rs.Fields("name").Value + "|");
        Response.Write(rs("name") + "|");          // default member
        Response.Write(rs("name") == "alpha");
        Response.Write("|" + (rs("qty") + 1));     // 3 + 1
        Response.Write("|" + parseInt(rs("qty"), 10));
        Response.Write("|" + (rs(0) + ""));        // first column, by index
        rs.Close(); conn.Close();
        %>
        """
        with _Docroot() as doc:
            doc.page("fields.asp", source)
            status, body = doc.render("fields.asp")
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(),
                         "alpha|alpha|alpha|True|4|3|alpha")

    def test_null_column_reads_as_null(self):
        source = _JSCRIPT + """\
        <%
        """ + _ADO_SETUP + """
        var direct = rs("note").Value;
        var viaFields = rs.Fields("note").Value;
        Response.Write(String(direct) + "|");
        Response.Write(String(viaFields) + "|");
        Response.Write(viaFields === null);
        Response.Write("|" + (viaFields == null));         // null == null
        Response.Write("|" + typeof viaFields);            // used to be "function"
        Response.Write("|" + (rs("note") == null));        // the Field object, not null
        Response.Write("|" + IsNull(rs("note").Value));
        rs.Close(); conn.Close();
        %>
        """
        with _Docroot() as doc:
            doc.page("nulls.asp", source)
            status, body = doc.render("nulls.asp")
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(),
                         "null|null|True|true|object|false|true")

    def test_vbscript_keeps_the_default_member(self):
        # The JScript view must not change what a VBScript page sees.
        source = """\
        <%
        Dim fso, db, conn, rs
        Set fso = Server.CreateObject("Scripting.FileSystemObject")
        db = Server.MapPath("review.db")
        If fso.FileExists(db) Then fso.DeleteFile db
        Set conn = Server.CreateObject("ADODB.Connection")
        conn.Open "Provider=SQLite;Data Source=" & db
        conn.Execute "CREATE TABLE t (name TEXT, qty INTEGER, note TEXT)"
        conn.Execute "INSERT INTO t (name, qty, note) VALUES ('alpha', 3, NULL)"
        Set rs = conn.Execute("SELECT name, qty, note FROM t")
        Response.Write rs("name") & "|"
        Response.Write rs.Fields("name").Value & "|"
        Response.Write (rs("qty") + 1) & "|"
        Response.Write IsNull(rs("note")) & "|"
        Response.Write rs("note") & ""
        rs.Close() : conn.Close()
        %>
        """
        with _Docroot() as doc:
            doc.page("fields_vb.asp", source)
            status, body = doc.render("fields_vb.asp")
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "alpha|alpha|4|True|")


class TestRequestCollectionItem(unittest.TestCase):
    """Defect 3: the item is an IStringList.

    A key that is in no collection is still an item, not Empty - see
    tests/test_jscript_parity.py, which pins the full shape IIS reports.
    """

    def test_querystring_item(self):
        source = _JSCRIPT + """\
        <%
        var q = Request.QueryString("id");
        Response.Write(typeof q + "|");
        Response.Write(q.Count + "|");
        Response.Write(q.Item(1) + "|");
        Response.Write(q(2) + "|");               // default member with index
        Response.Write(String(q) + "|");          // values joined with ", "
        Response.Write((q == "7, 8") + "|");
        Response.Write(Request.QueryString.Count + "|");
        Response.Write(String(Request.QueryString("missing")));
        Response.Write("|" + typeof Request.QueryString("missing"));
        Response.Write("|" + (Request.QueryString("id") + "!"));
        %>
        """
        with _Docroot() as doc:
            doc.page("qs.asp", source)
            status, body = doc.render("qs.asp", query="id=7&id=8")
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(),
                         "object|2|7|8|7, 8|true|1|undefined|object|7, 8!")

    def test_form_item(self):
        source = _JSCRIPT + """\
        <%
        var f = Request.Form("field");
        Response.Write(f.Count + "|");
        Response.Write(f(1) + "|");
        Response.Write(String(Request.Form("missing")));
        %>
        """
        with _Docroot() as doc:
            doc.page("form.asp", source)
            status, body = doc.render(
                "form.asp", method="POST", body=b"field=hello&field=world")
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "2|hello|undefined")

    def test_vbscript_item_unchanged(self):
        source = """\
        <%
        Response.Write Request.QueryString("id") & "|"
        Response.Write Request.QueryString("id").Count & "|"
        Response.Write Request.QueryString("id")(2) & "|"
        Response.Write CLng(Request.QueryString("missing") = "") & "|"
        Response.Write Request.QueryString("missing").Count
        %>
        """
        with _Docroot() as doc:
            doc.page("qs_vb.asp", source)
            status, body = doc.render("qs_vb.asp", query="id=7&id=8")
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "7, 8|2|8|-1|0")


class TestOptionExplicitPlacement(unittest.TestCase):
    """Defect 4: a misplaced Option Explicit is a compilation error."""

    def _assert_rejected(self, name, source, line):
        with _Docroot() as doc:
            doc.page(name, source)
            status, body = doc.render(name)
        self.assertEqual(status, 500, body)
        self.assertIn("Statement expected", body)
        self.assertIn(", line %d" % line, body)
        return body

    def test_after_a_statement_in_the_same_block(self):
        self._assert_rejected("oe_after.asp", """\
            <%
            Dim x
            x = 1
            Option Explicit
            x = 2
            %>
            """, 4)

    def test_in_a_later_block(self):
        self._assert_rejected("oe_block2.asp", """\
            <%
            Dim v
            v = 3
            %>
            <%
            Option Explicit
            %>
            """, 6)

    def test_after_an_expression_block(self):
        self._assert_rejected("oe_expr.asp", """\
            <%
            Dim v
            v = 3
            %>
            <%= v %>
            <%
            Option Explicit
            %>
            """, 7)

    def test_first_statement_still_accepted(self):
        source = """\
            <%
            Option Explicit
            Dim y
            y = 5
            %>
            <%= y %>
            """
        with _Docroot() as doc:
            doc.page("oe_ok.asp", source)
            status, body = doc.render("oe_ok.asp")
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "5")

    def test_jscript_page_untouched(self):
        source = _JSCRIPT + """\
            <%
            var x = 1 + 1;
            Response.Write(x);
            %>
            """
        with _Docroot() as doc:
            doc.page("oe_js.asp", source)
            status, body = doc.render("oe_js.asp")
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "2")


if __name__ == "__main__":
    unittest.main()
