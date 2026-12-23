"""Cover for the JScript details the MAE/Mo framework (MoAspEnginer) relies on.

Running a real Mo 3.1 site on the engine surfaced five gaps that no plain
ECMAScript test would notice, because JScript made different choices from
ES3/ES5 and ASP code was written around them:

1. ``arguments.callee.caller`` reports the calling function.  Mo decides
   whether a template writes straight to the response or into a buffer with
   ``M.Buffer = !(arguments.callee.caller == M.display)``; without ``caller``
   the comparison was always false and every page came back empty.
2. ``new Function(...)`` compiles with the page's ASP semantics, so the
   JScript default-member assignment ``Session(key) = value`` stays legal
   inside a function built at run time (Mo compiles its libraries that way).
3. Unmatched capturing groups read as ``""`` and not ``undefined`` in
   ``RegExp.exec``; Mo's ``Mo.U()`` feeds ``match[3]`` straight into
   ``String.prototype.split``.
4. ``ADODB.Stream.LoadFromFile`` hides a byte order mark, the way IIS does.
   Mo reads ``<script>``-wrapped libraries through it and its regex anchors on
   ``<script``, which a leading BOM breaks.
5. ``ActiveXObject`` is constructible with ``new`` (the ctor used to be wired
   with the wrong signature and raised a Python TypeError).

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
from ASPPY.jsscript import Runtime, run_capture as run_source  # noqa: E402

_JSCRIPT = '<%@ LANGUAGE="JScript" %>\n'


class _Docroot:
    """A throwaway docroot with the pages a test needs."""

    def __init__(self):
        self.path = tempfile.mkdtemp(prefix="asppy-mae-")

    def page(self, name, source):
        target = os.path.join(self.path, name)
        with open(target, "w", encoding="utf-8", newline="\n") as fh:
            fh.write(textwrap.dedent(source))
        return target

    def data(self, name, text, encoding="utf-8", newline="\n", bom=False):
        target = os.path.join(self.path, name)
        with open(target, "w", encoding=encoding, newline=newline) as fh:
            if bom:
                fh.write("\ufeff")
            fh.write(text)
        return target

    def render(self, name, **kwargs):
        res = render_file(os.path.join(self.path, name), docroot=self.path, **kwargs)
        return res.status_code, res.body.decode("utf-8", "replace").replace("\r\n", "\n")

    def __enter__(self):
        return self

    def __exit__(self, *exc):
        shutil.rmtree(self.path, ignore_errors=True)


def _render_page(source, name="page.asp", **kwargs):
    with _Docroot() as doc:
        doc.page(name, source)
        return doc.render(name, **kwargs)


class TestCallerChain(unittest.TestCase):
    """Gap 1: ``arguments.callee.caller``."""

    def test_engine_level_caller(self):
        # The idiom Mo uses: ask the running function who called it.
        source = """
            function outer() { return inner(); }
            function inner() { return arguments.callee.caller === outer; }
            String(outer());
        """
        self.assertEqual(run_source(Runtime(), source), "true")

    def test_engine_level_callee_is_the_function(self):
        source = """
            function f() { return typeof arguments.callee; }
            f();
        """
        self.assertEqual(run_source(Runtime(), source), "function")

    def test_no_caller_reads_as_null(self):
        # A function called from global code has no caller, in JScript too.
        source = """
            function f() { return arguments.callee.caller === null; }
            String(f());
        """
        self.assertEqual(run_source(Runtime(), source), "true")

    def test_page_caller_chain(self):
        source = _JSCRIPT + """\
            <%
            function outer() { return inner(); }
            function inner() {
                return (arguments.callee.caller === outer) + "|" +
                       (typeof arguments.callee.caller) + "|" +
                       (typeof arguments.callee);
            }
            Response.Write(outer());
            %>
            """
        status, body = _render_page(source, "caller.asp")
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "true|function|function")

    def test_buffer_decision_like_mo_display(self):
        # The exact shape of Mo.js: `M.Buffer = !(arguments.callee.caller == M.display)`.
        source = _JSCRIPT + """\
            <%
            var M = { display: function () { return M.fetch("x"); } };
            M.fetch = function () {
                var buffered = !(arguments.callee.caller == M.display);
                return buffered ? "buffered" : "direct";
            };
            Response.Write(M.display());
            %>
            """
        status, body = _render_page(source, "buffer.asp")
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "direct")


class TestRuntimeFunctionAspMode(unittest.TestCase):
    """Gap 2: ``new Function`` keeps ASP semantics."""

    def test_default_member_assignment_in_new_function(self):
        source = _JSCRIPT + """\
            <%
            // Mo compiles its libraries with new Function(...) and they assign
            // to ASP collections through the default member.
            var compile = new Function("key",
                'Session(key) = "v"; return Session(key);');
            Response.Write(compile("Probe"));
            %>
            """
        status, body = _render_page(source, "newfn.asp")
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "v")

    def test_plain_new_function_still_works(self):
        source = _JSCRIPT + """\
            <%
            var add = new Function("a", "b", "return a + b;");
            Response.Write(add(2, 3));
            %>
            """
        status, body = _render_page(source, "newfn_plain.asp")
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "5")


class TestRegExpGroups(unittest.TestCase):
    """Gap 3: unmatched groups are empty strings in JScript."""

    def test_engine_level_exec_groups(self):
        cases = {
            # A group that did not take part in the match is "" and not undefined.
            '(function(){var m=/(a)?(b)?/.exec("b"); return typeof m[1]+"|"+(m[1]==="")+"|"+m.length;})()':
                "string|true|3",
            '(function(){var m=/(a)(b)/.exec("ab"); return m[1]+m[2];})()': "ab",
            # String.replace with $1 still inserts nothing for a missed group.
            '(function(){return "ab".replace(/(x)?(a)/, "<$1|$2>");})()': "<|a>b",
        }
        rt = Runtime()
        for source, expected in cases.items():
            with self.subTest(source=source):
                self.assertEqual(run_source(rt, source), expected)

    def test_page_group_into_split(self):
        # Mo.U(): `match[3]` is passed to split() even when the query is absent.
        source = _JSCRIPT + """\
            <%
            var m = /^([^?]*)(\\?)?(.*)$/.exec("/home/index");
            Response.Write(typeof m[2] + "|" + (m[2] === "") + "|");
            Response.Write(m[3].split("&").length + "|");
            Response.Write(m[2].split("&").length);
            %>
            """
        status, body = _render_page(source, "groups.asp")
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "string|true|1|1")


class TestStreamByteOrderMark(unittest.TestCase):
    """Gap 4: ADODB.Stream.LoadFromFile hides a BOM."""

    def _read_first_chars(self, filename, charset="utf-8", bom=True, write=None):
        source = _JSCRIPT + """\
            <%
            var stream = Server.CreateObject("ADODB.Stream");
            stream.Type = 2;                     // adTypeText
            stream.Charset = "__CHARSET__";
            stream.Open();
            stream.LoadFromFile(Server.MapPath("__FILE__"));
            var text = stream.ReadText();
            stream.Close();
            Response.Write((text.charCodeAt(0) === 60) + "|");   // '<'
            Response.Write(text.substring(0, 7));
            %>
            """
        source = source.replace("__CHARSET__", charset).replace("__FILE__", filename)
        with _Docroot() as doc:
            doc.data(filename, "<script>x</script>rest", encoding=write or charset,
                     bom=False if (write or charset) == "utf-16" else bom)
            doc.page("stream.asp", source)
            return doc.render("stream.asp")

    def test_utf8_bom_is_stripped(self):
        status, body = self._read_first_chars("bom8.js")
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "true|<script")

    def test_utf16_bom_is_stripped(self):
        # `unicode` is ADODB's name for UTF-16; Python writes the BOM itself.
        status, body = self._read_first_chars("bom16.js", charset="unicode", write="utf-16")
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "true|<script")

    def test_file_without_bom_is_untouched(self):
        status, body = self._read_first_chars("plain.js", bom=False)
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "true|<script")


class TestActiveXObjectConstruction(unittest.TestCase):
    """Gap 5: ``new ActiveXObject(...)`` must not raise."""

    def test_new_active_x_object(self):
        source = _JSCRIPT + """\
            <%
            var fso = new ActiveXObject("Scripting.FileSystemObject");
            Response.Write(typeof fso.FileExists + "|");
            Response.Write(fso.FileExists(Server.MapPath("ax.asp")) + "|");
            var alsoPlain = ActiveXObject("Scripting.FileSystemObject");
            Response.Write(alsoPlain.FileExists(Server.MapPath("nope.txt")));
            %>
            """
        status, body = _render_page(source, "ax.asp")
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "function|true|false")


if __name__ == "__main__":
    unittest.main()
