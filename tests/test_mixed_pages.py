"""Mixed-language pages: IIS execution order and cross-engine values (10-13).

The second half of PieterCooreman's IIS comparison (see PR #30).  These are the
rules a page that mixes VBScript and JScript depends on:

10. A ``<script runat="server">`` block written in ANOTHER language than the
    page's runs before the page's own script, wherever it sits in the file;
    blocks in the page's own language keep document order, and a ``Dim`` is a
    compile-time global (visible, Empty, before the block that assigns it).
11. VBScript reads members of a JScript object or array (``o.n``,
    ``arr.length``, ``o.method()``), and a JScript function called from
    VBScript can call a VBScript function with arguments in turn.
12. ``Response.Write([1, 2])`` writes ``1,2`` and ``Response.Write(true)``
    writes ``True`` (the COM call sees a VARIANT, not JScript's spelling).
13. ``Response.End()`` unwinds without running ``finally``; a real error still
    runs it.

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
_VBSCRIPT = '<%@ LANGUAGE="VBScript" %>\n'


class _Docroot:
    def __init__(self):
        self.path = tempfile.mkdtemp(prefix="asppy-mixed-")

    def page(self, name, source):
        with open(os.path.join(self.path, name), "w", encoding="utf-8", newline="\n") as fh:
            fh.write(textwrap.dedent(source))

    def render(self, name, **kwargs):
        res = render_file(os.path.join(self.path, name), docroot=self.path, **kwargs)
        return res.status_code, res.body.decode("utf-8", "replace").replace("\r\n", "\n")

    def __enter__(self):
        return self

    def __exit__(self, *exc):
        shutil.rmtree(self.path, ignore_errors=True)


def render_page(source, name="page.asp", **kwargs):
    with _Docroot() as doc:
        doc.page(name, source)
        return doc.render(name, **kwargs)


class TestBlockOrder(unittest.TestCase):
    """Item 10: the other language's blocks run first."""

    def test_foreign_vbscript_block_runs_before_inline(self):
        # A JScript page whose VBScript block (last in the file) initialises a
        # global and defines a function the inline JScript uses.
        source = _JSCRIPT + """\
            <%
            Response.Write("gv=" + vbg + "|sum=" + VBAdd(2, 3) + "|");
            %>
            <script runat="server" language="VBScript">
            Dim vbg
            vbg = 42
            Function VBAdd(a, b)
                VBAdd = a + b
            End Function
            </script>
            """
        status, body = render_page(source)
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "gv=42|sum=5|")

    def test_foreign_jscript_block_runs_before_inline(self):
        # The mirror image, with the block writing to the response: its output
        # comes first, and the VBScript below sees the value it assigned.
        source = _VBSCRIPT + """\
            <% Response.Write "inline:" & jv & "|" %>
            <script runat="server" language="JScript">
            var jv = 11;
            Response.Write("jsblock|");
            </script>
            """
        status, body = render_page(source)
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "jsblock|inline:11|")

    def test_own_language_block_keeps_document_order(self):
        # A VBScript block on a VBScript page is part of the page's own script:
        # it runs where it stands, not before the inline code.
        source = _VBSCRIPT + """\
            <% Response.Write "a|" %>
            <script runat="server" language="VBScript">
            Response.Write "m|"
            </script>
            <% Response.Write "b|" %>
            """
        status, body = render_page(source)
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "a|m|b|")

    def test_dim_is_a_compile_time_global(self):
        # `Dim gv` exists (Empty) before the block that assigns it runs, so the
        # other language reads undefined instead of hitting error 1391.
        source = _VBSCRIPT + """\
            <%
            Dim gv
            gv = 42
            %>
            <script runat="server" language="JScript">
            Response.Write(typeof gv + "|" + (gv == null) + "|" + (gv == undefined));
            </script>
            """
        status, body = render_page(source)
        self.assertEqual(status, 200, body)
        # Empty converts to undefined, which equals null as well as undefined.
        self.assertEqual(body.strip(), "undefined|true|true")


class TestCrossEngineValues(unittest.TestCase):
    """Item 11: members and calls work in both directions."""

    def test_vbscript_reads_jscript_members(self):
        source = _VBSCRIPT + """\
            <script runat="server" language="JScript">
            var shared = {n: 5, twice: function (x) { return x * 2; }};
            function mk() { return [10, 20]; }
            function mkobj() { return {n: 7}; }
            </script>
            <%
            Response.Write shared.n & "|" & shared.twice(4) & "|"
            Response.Write mkobj().n & "|"
            Response.Write mk()(1) & "|"
            Response.Write mk().length & "|"
            %>
            """
        status, body = render_page(source)
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "5|8|7|20|2|")

    def test_js_function_from_vb_calls_vb_function_with_args(self):
        source = _VBSCRIPT + """\
            <%
            Function VBAdd(a, b)
                VBAdd = a + b
            End Function
            %>
            <script runat="server" language="JScript">
            function jsf(a, b) { return VBAdd(a, b) * 10; }
            function jsSum() { return VBAdd(4, 5); }
            </script>
            <% Response.Write "r=" & jsf(2, 3) & "|s=" & jsSum() & "|" %>
            """
        status, body = render_page(source)
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "r=50|s=9|")

    def test_vbscript_reads_jscript_global_variable(self):
        # The plain-variable case: a JS global mirrored into the VBScript env.
        source = _VBSCRIPT + """\
            <script runat="server" language="JScript">
            var counter = 3;
            function bump() { counter = counter + 1; return counter; }
            </script>
            <%
            Response.Write counter & "|"
            Response.Write bump() & "|"
            Response.Write counter & "|"
            %>
            """
        status, body = render_page(source)
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "3|4|4|")


class TestResponseWriteValues(unittest.TestCase):
    """Item 12: what the COM call sees when JScript passes it a value."""

    def test_array_writes_joined_text(self):
        source = _JSCRIPT + """\
            <%
            Response.Write([1, 2]);
            Response.Write("|");
            Response.Write([1, 2].join("-"));
            %>
            """
        status, body = render_page(source)
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "1,2|1-2")

    def test_boolean_writes_true_false(self):
        source = _JSCRIPT + """\
            <%
            Response.Write(true);
            Response.Write("|");
            Response.Write(false);
            Response.Write("|");
            Response.Write("b=" + true);   // string context stays jscript's own
            %>
            """
        status, body = render_page(source)
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "True|False|b=true")


class TestResponseEndUnwinds(unittest.TestCase):
    """Item 13: Response.End() does not run finally blocks."""

    def test_end_skips_finally_in_body(self):
        source = _JSCRIPT + """\
            <%
            try {
                Response.Write("a|");
                Response.End();
            } finally {
                Response.Write("finally|");
            }
            %>
            after
            """
        status, body = render_page(source)
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "a|")

    def test_end_skips_finally_after_catch(self):
        source = _JSCRIPT + """\
            <%
            try { throw new Error("x"); }
            catch (e) { Response.Write("caught|"); Response.End(); }
            finally { Response.Write("finally|"); }
            %>
            """
        status, body = render_page(source)
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "caught|")

    def test_end_from_vbscript_skips_js_finally(self):
        source = _VBSCRIPT + """\
            <%
            Sub StopIt()
                Response.End
            End Sub
            %>
            <script runat="server" language="JScript">
            try { StopIt(); } finally { Response.Write("finally|"); }
            Response.Write("after|");
            </script>
            """
        status, body = render_page(source)
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "")

    def test_real_error_still_runs_finally(self):
        source = _JSCRIPT + """\
            <%
            try { throw new Error("boom"); }
            finally { Response.Write("finally|"); }
            %>
            """
        status, body = render_page(source)
        self.assertEqual(status, 500)
        self.assertTrue(body.startswith("finally|"), body[:40])
        self.assertIn("boom", body)


if __name__ == "__main__":
    unittest.main()
