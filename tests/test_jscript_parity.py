"""Engine parity items from PieterCooreman's IIS comparison (group 2-7).

Each test renders a JScript page that has to behave the way IIS does.  The
group is "differences that break common pages" rather than cosmetic drift:

2. Python/COM failures are catchable:  ``try { Server.CreateObject("No.Such") }
   catch (e) {}`` must not produce a 500 page, and neither must a missing file
   or a duplicate Dictionary key.
3. ``parseInt`` copes with junk (``parseInt("")`` is ``NaN``) and keeps the
   JScript octal rule: ``parseInt("010")`` is 8, ``parseInt("08")`` is 0.
4. Errors carry ``number`` and ``description``; ``new Error(5, "d")`` sets
   number 5 and message "d", while ``new Error("m")`` leaves ``number``
   undefined.  An undefined variable reads ``-2146823279`` (0x800A1391).
5. ``Session("n")++`` and ``Session("n") += 1`` compile (ASP flavour).
6. An object stored in ``Session`` or a ``Dictionary`` keeps its properties.
7. ``Dictionary.Keys()`` / ``.Items()`` are callable and return arrays.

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
    def __init__(self):
        self.path = tempfile.mkdtemp(prefix="asppy-parity-")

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


class TestCatchableHostErrors(unittest.TestCase):
    """Item 2: an ASP/COM failure is a thrown value, not a dead page."""

    def test_unknown_progid_is_catchable(self):
        source = _JSCRIPT + """\
            <%
            var seen = "no-throw";
            try { Server.CreateObject("No.Such.ProgID"); }
            catch (e) { seen = "caught:" + e.description + ":" + e.number; }
            Response.Write(seen);
            %>
            """
        status, body = render_page(source, "catch_progid.asp")
        self.assertEqual(status, 200, body)
        # 0x800401F3 as the signed number IIS reports.
        self.assertEqual(body.strip(),
                         "caught:006~ASP 0177~Server.CreateObject failed~800401f3:"
                         "-2147221005")

    def test_new_active_x_object_failure_is_catchable(self):
        source = _JSCRIPT + """\
            <%
            var seen = "no-throw";
            try { var x = new ActiveXObject("No.Such.ProgID"); }
            catch (e) { seen = "caught:" + e.number; }
            Response.Write(seen);
            %>
            """
        status, body = render_page(source, "catch_ax.asp")
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "caught:-2147221005")

    def test_missing_file_is_catchable_and_page_goes_on(self):
        source = _JSCRIPT + """\
            <%
            var fso = Server.CreateObject("Scripting.FileSystemObject");
            var text = "unread";
            try { fso.OpenTextFile(Server.MapPath("nope.txt"), 1).ReadAll(); }
            catch (e) { text = "caught:" + e.description; }
            Response.Write(text + "|still running");
            %>
            """
        status, body = render_page(source, "catch_file.asp")
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "caught:File not found|still running")

    def test_duplicate_dictionary_key_is_catchable(self):
        source = _JSCRIPT + """\
            <%
            var d = Server.CreateObject("Scripting.Dictionary");
            d.Add("k", 1);
            var seen = "no-throw";
            try { d.Add("k", 2); } catch (e) { seen = "caught:" + e.number; }
            Response.Write(seen + "|" + d("k"));
            %>
            """
        status, body = render_page(source, "catch_dup.asp")
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "caught:-2146827831|1")


class TestParseIntQuirks(unittest.TestCase):
    """Item 3 (and the octal half of item 19)."""

    def test_engine_cases(self):
        cases = [
            ('parseInt("")', "NaN"),
            ('parseInt("")', "NaN"),
            ('parseInt("  ")', "NaN"),
            ('parseInt("abc")', "NaN"),
            ('parseInt("42px")', 42.0),
            ('parseInt("010")', 8.0),
            ('parseInt("08")', 0.0),
            ('parseInt("-077")', -63.0),
            ('parseInt("010", 16)', 16.0),
            ('parseInt("0x1f")', 31.0),
        ]
        rt = Runtime()
        for source, expected in cases:
            with self.subTest(source=source):
                got = run_source(rt, source)
                if isinstance(expected, str):
                    self.assertIsInstance(got, float)
                    self.assertNotEqual(got, got, "%s must be NaN" % source)
                else:
                    self.assertEqual(float(got), expected)

    def test_page_does_not_die(self):
        source = _JSCRIPT + """\
            <%
            Response.Write(parseInt("") + "|" + parseInt("010") + "|" + parseInt("08"));
            %>
            """
        status, body = render_page(source, "pint.asp")
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "NaN|8|0")


class TestErrorProperties(unittest.TestCase):
    """Item 4: number / description on both thrown and constructed errors."""

    def test_runtime_error_number(self):
        source = _JSCRIPT + """\
            <%
            try { var x = missingThing + 1; }
            catch (e) {
                Response.Write(e.number + "|" + e.description + "|" + e.message);
            }
            %>
            """
        status, body = render_page(source, "errnum.asp")
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(),
                         "-2146823279|'missingThing' is undefined|"
                         "'missingThing' is undefined")

    def test_new_error_with_number(self):
        source = _JSCRIPT + """\
            <%
            var e = new Error(5, "d");
            Response.Write(e.number + "|" + e.message + "|" + e.description + "|");
            var plain = new Error("m");
            Response.Write(typeof plain.number + "|" + plain.message + "|" + plain.description);
            %>
            """
        status, body = render_page(source, "errctor.asp")
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "5|d|d|undefined|m|m")

    def test_type_error_number_matches_iis(self):
        # null.foo is 0x800A138F, i.e. -2146823281 on IIS.
        source = _JSCRIPT + """\
            <%
            try { var q = null; q.foo; } catch (e) { Response.Write(e.number); }
            %>
            """
        status, body = render_page(source, "errtype.asp")
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "-2146823281")


class TestCollectionCompoundAssignment(unittest.TestCase):
    """Item 5: ++/-- and compound assignment through a default member."""

    def test_increment_and_compound_add(self):
        source = _JSCRIPT + """\
            <%
            Session("n") = 1;
            Session("n")++;
            ++Session("n");
            Session("n") += 2;
            Response.Write(Session("n") + "|");
            Session("s") = "a";
            Session("s") += "b";
            Response.Write(Session("s") + "|");
            Application("m") = 10;
            Application("m") -= 4;
            Response.Write(Application("m"));
            %>
            """
        status, body = render_page(source, "compound.asp")
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "5|ab|6")

    def test_postfix_returns_old_value(self):
        source = _JSCRIPT + """\
            <%
            Session("c") = 7;
            var old = Session("c")++;
            Response.Write(old + "|" + Session("c"));
            %>
            """
        status, body = render_page(source, "compound2.asp")
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "7|8")


class TestObjectRoundTrip(unittest.TestCase):
    """Item 6: an object keeps its properties through Session / Dictionary."""

    def test_session_round_trip(self):
        source = _JSCRIPT + """\
            <%
            Session("o") = {x: 5, s: "t"};
            Response.Write(Session("o").x + "|" + Session("o").s + "|");
            Session("o").x = 6;
            Response.Write(Session("o").x + "|");
            Session("o").added = true;
            Response.Write(Session("o").added);
            %>
            """
        status, body = render_page(source, "obj_session.asp")
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "5|t|6|True")

    def test_dictionary_round_trip(self):
        source = _JSCRIPT + """\
            <%
            var d = Server.CreateObject("Scripting.Dictionary");
            d.Add("o", {y: 7});
            Response.Write(d("o").y + "|");
            d("o").y = 8;
            Response.Write(d("o").y);
            %>
            """
        status, body = render_page(source, "obj_dict.asp")
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "7|8")


class TestDictionaryArrays(unittest.TestCase):
    """Item 7: Keys() and Items() are callable from JScript."""

    def test_keys_and_items(self):
        source = _JSCRIPT + """\
            <%
            var d = Server.CreateObject("Scripting.Dictionary");
            d.Add("a", 1); d.Add("b", 2);
            var ks = d.Keys();
            var vs = d.Items();
            Response.Write(ks.length + "|" + ks[0] + ks[1] + "|");
            Response.Write(vs.length + "|" + vs[0] + vs[1] + "|");
            // Reading them without the call keeps working (VBScript habit).
            Response.Write(d.Keys.length + "|" + d.Items.length);
            %>
            """
        status, body = render_page(source, "dicarrays.asp")
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "2|ab|2|12|2|2")

    def test_enumerator_over_keys(self):
        source = _JSCRIPT + """\
            <%
            var d = Server.CreateObject("Scripting.Dictionary");
            d.Add("a", 1); d.Add("b", 2);
            var e = new Enumerator(d.Keys());
            var out = "";
            for (; !e.atEnd(); e.moveNext()) { out += e.item(); }
            Response.Write(out);
            %>
            """
        status, body = render_page(source, "dicenum.asp")
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "ab")


class TestMissingRequestKey(unittest.TestCase):
    """Item 8: a missing key is an empty item object, not `undefined`."""

    def test_querystring_missing_key(self):
        source = _JSCRIPT + """\
            <%
            var q = Request.QueryString("missing");
            Response.Write(typeof q + "|" + q.Count + "|" + String(q) + "|");
            Response.Write((q == null) + "|" + (q == undefined) + "|");
            Response.Write((q == "undefined") + "|" + (q.Count == 0) + "|");
            Response.Write(typeof q.Item + "|" + String(q.Item) + "|");
            Response.Write(typeof q.Item(1));
            %>
            """
        status, body = render_page(source, "missing_qs.asp")
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(),
                         "object|0|undefined|false|false|true|true|"
                         "object|undefined|undefined")

    def test_form_and_aggregate_request_agree(self):
        source = _JSCRIPT + """\
            <%
            var f = Request.Form("nope");
            var a = Request("nothere");
            Response.Write(typeof f + "/" + f.Count + "/" + String(f) + "|");
            Response.Write(typeof a + "/" + a.Count + "/" + String(a) + "|");
            Response.Write((f == null) + "/" + (a == null));
            %>
            """
        status, body = render_page(source, "missing_form.asp")
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(),
                         "object/0/undefined|object/0/undefined|false/false")

    def test_present_key_is_unchanged(self):
        source = _JSCRIPT + """\
            <%
            var q = Request.QueryString("id");
            Response.Write(typeof q + "|" + q.Count + "|" + String(q) + "|");
            Response.Write(q(1) + "|" + (q == "7, 8") + "|" + (q == null));
            %>
            """
        status, body = render_page(source, "present_qs.asp", query="id=7&id=8")
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "object|2|7, 8|7|true|false")

    def test_vbscript_still_sees_an_empty_string(self):
        # The JScript shape must not leak into VBScript, which prints "".
        source = """\
            <%
            Response.Write "[" & Request.QueryString("missing") & "]|"
            Response.Write CLng(Request.QueryString("missing") = "") & "|"
            Response.Write Request.QueryString("missing").Count
            %>
            """
        status, body = render_page(source, "missing_vb.asp")
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "[]|-1|0")


class TestRequestItemShape(unittest.TestCase):
    """Item 9: Enumerator, `.Item` without the call, positional access."""

    def test_enumerator_walks_the_values(self):
        source = _JSCRIPT + """\
            <%
            var q = Request.QueryString("id");
            var e = new Enumerator(q);
            var out = [];
            for (; !e.atEnd(); e.moveNext()) { out.push(e.item()); }
            Response.Write(out.length + "|" + out.join(","));
            %>
            """
        status, body = render_page(source, "enum_item.asp", query="id=7&id=8")
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "2|7,8")

    def test_item_is_the_value_not_a_function(self):
        source = _JSCRIPT + """\
            <%
            var q = Request.QueryString("id");
            Response.Write(typeof q.Item + "|" + String(q.Item) + "|");
            Response.Write(q.Item(1) + "|" + q.Item(2));
            %>
            """
        status, body = render_page(source, "item_shape.asp", query="id=7&id=8")
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "object|7, 8|7|8")

    def test_positional_key(self):
        source = _JSCRIPT + """\
            <%
            Response.Write(String(Request.QueryString(1)) + "|");
            Response.Write(Request.QueryString(1).Count + "|");
            Response.Write(String(Request.Form(1)));
            %>
            """
        status, body = render_page(source, "positional.asp", query="id=7&id=8",
                                   method="POST", body=b"field=hello&field=world")
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "7, 8|2|hello, world")


if __name__ == "__main__":
    unittest.main()
