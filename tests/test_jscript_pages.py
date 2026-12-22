"""End-to-end tests: render .asp pages and compare with golden output.

Every page under ``www_jscript/`` exercises one area of the engine; the file
``tests/expected/<page>.txt`` holds the exact bytes the page must produce.
The same pages are also scanned by ``asppy-check``, so they double as
regression cover for the whole pipeline.

Run:  python -m unittest discover -s tests -t .
"""

import os
import sys
import unittest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from ASPPY.cli import render_file  # noqa: E402

DOCROOT = os.path.join(ROOT, "www_jscript")
EXPECTED = os.path.join(ROOT, "tests", "expected")


def render(rel, **kwargs):
    return render_file(os.path.join(DOCROOT, rel), docroot=DOCROOT, **kwargs)


def body_of(rel, **kwargs):
    res = render(rel, **kwargs)
    return res.status_code, res.body.decode("utf-8").replace("\r\n", "\n")


class TestGoldenPages(unittest.TestCase):
    """Each page's output must match its golden file byte for byte."""

    def test_all_pages(self):
        names = sorted(n for n in os.listdir(EXPECTED) if n.endswith(".txt"))
        self.assertGreaterEqual(len(names), 16)
        for name in names:
            with self.subTest(page=name):
                with open(os.path.join(EXPECTED, name), encoding="utf-8", newline="") as fh:
                    golden = fh.read().replace("\r\n", "\n")
                status, body = body_of(name[:-4] + ".asp", query="q=ali")
                self.assertEqual(status, 200)
                self.assertEqual(body, golden)


class TestPageSemantics(unittest.TestCase):
    """Spot checks that pin behaviour a golden file alone would not explain."""

    def test_jscript_page_runs_in_jscript(self):
        # VBScript would reject `var`; the directive selects the engine.
        status, body = body_of("01_basics.asp")
        self.assertEqual(status, 200)
        self.assertTrue(body.startswith("7|2.5|"))

    def test_html_and_expressions_interleave(self):
        status, body = body_of("16_html.asp")
        self.assertEqual(status, 200)
        self.assertIn('<p>Literal "text" &amp; &#1040;&#1041; stays as-is.</p>', body)
        self.assertIn("<h1>Hello World</h1>", body)
        self.assertIn("<li>A</li>", body)
        self.assertIn("<p>3</p>", body)

    def test_asp_objects_are_shared(self):
        status, body = body_of("11_asp_objects.asp", query="q=ali")
        self.assertEqual(status, 200)
        fields = body.split("|")
        self.assertEqual(fields[0], "ali")          # Request.QueryString
        self.assertEqual(fields[3], "GET")          # Request.ServerVariables
        self.assertEqual(fields[4], "&lt;b&gt;&amp;")  # Server.HTMLEncode
        self.assertEqual(fields[7], "5")            # Session write/read
        self.assertEqual(fields[8], "app")          # Application write/read
        self.assertEqual(fields[9], "v")            # CreateObject + default member

    def test_vb_page_calls_jscript_and_back(self):
        status, body = body_of("12_mixed.asp")
        self.assertEqual(status, 200)
        # VB inline -> JS function, JS -> VB function, both directions.
        self.assertEqual(body, "MIXED|6|HELLO JS|abab")

    def test_include_inherits_page_language(self):
        # helpers.inc holds bare `<% function ... %>` with no directive of its
        # own; it must be compiled as JScript because the page is.
        status, body = body_of("15_include.asp")
        self.assertEqual(status, 200)
        fields = body.split("|")
        self.assertEqual(fields[0], "42")     # from the include
        self.assertEqual(fields[2], "9")      # from <script src="inc/lib.js">


class TestErrorReporting(unittest.TestCase):
    def test_jscript_runtime_error_page(self):
        tmp = os.path.join(DOCROOT, "_err_runtime.asp")
        with open(tmp, "w", encoding="utf-8") as f:
            f.write('<%@ Language="JScript" %>\n<% var x = missingName + 1; %>\n')
        try:
            res = render("_err_runtime.asp")
        finally:
            os.remove(tmp)
        body = res.body.decode("utf-8")
        self.assertEqual(res.status_code, 500)
        self.assertIn("Microsoft JScript runtime error '800a1391'", body)
        self.assertIn("'missingName' is undefined", body)
        self.assertIn(", line 2", body)

    def test_jscript_syntax_error_page(self):
        tmp = os.path.join(DOCROOT, "_err_syntax.asp")
        with open(tmp, "w", encoding="utf-8") as f:
            f.write('<%@ Language="JScript" %>\n<% if (1 { } %>\n')
        try:
            res = render("_err_syntax.asp")
        finally:
            os.remove(tmp)
        body = res.body.decode("utf-8")
        self.assertEqual(res.status_code, 500)
        self.assertIn("compilation error", body)

    def test_vbscript_error_still_names_vbscript(self):
        tmp = os.path.join(DOCROOT, "_err_vb.asp")
        with open(tmp, "w", encoding="utf-8") as f:
            f.write("<%\nResponse.Write 1 / 0\n%>\n")
        try:
            res = render("_err_vb.asp")
        finally:
            os.remove(tmp)
        body = res.body.decode("utf-8")
        self.assertEqual(res.status_code, 500)
        self.assertIn("Division by zero", body)
        self.assertNotIn("JScript", body)

    def test_missing_src_file_is_a_compile_error(self):
        tmp = os.path.join(DOCROOT, "_err_src.asp")
        with open(tmp, "w", encoding="utf-8") as f:
            f.write('<%@ Language="JScript" %>\n'
                    '<script runat="server" language="JScript" src="inc/nope.js"></script>\n')
        try:
            res = render("_err_src.asp")
        finally:
            os.remove(tmp)
        self.assertEqual(res.status_code, 500)
        self.assertIn("not found", res.body.decode("utf-8"))


class TestCheckSuite(unittest.TestCase):
    def test_asppy_check_passes(self):
        from ASPPY import check
        rc = check.main(["www_jscript"])
        self.assertEqual(rc, 0)


if __name__ == "__main__":
    unittest.main()
