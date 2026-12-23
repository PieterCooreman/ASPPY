"""Dates, text and numbers: items 14-20 of the IIS comparison.

The last stretch of PieterCooreman's IIS parity list (PR #30):

14. The time zone offset follows the *date*: a July date in a DST zone is an
    hour further east than a January one, so ``getTimezoneOffset()`` differs.
15. ``new Date("1/31/2020 3:04 PM")``, ``"2020/01/31 10:00"``, JScript's own
    ``toString()`` output and a trailing ``GMT`` all parse, and ``toString()``
    reads like IIS: ``Fri Jan 31 10:05:03 UTC+0100 2020``.
16. An ADO date field is a VT_DATE: ``typeof`` is ``"date"`` and
    ``new Date(rs("dt"))`` copies it.
17. ``match()``/``exec()`` return real arrays (``join`` works), set
    ``RegExp.$1`` and drop empty parts for a RegExp separator in ``split``.
18. ``(2.5).toFixed(0)`` is 3, ``(1.005).toFixed(2)`` is 1.01, ``Math.log(0)``
    is -Infinity and ``(0.5).toString(2)`` is 0.1.
19. ``arguments`` is linked to the parameters, ``parseInt("010")`` is 8.
20. ``"x".anchor("n")`` puts the text in the attribute.

Run:  python -m unittest discover -s tests -t .
"""

import datetime
import os
import shutil
import sys
import tempfile
import textwrap
import unittest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from ASPPY.cli import render_file  # noqa: E402
from ASPPY.jsscript import builtins_date  # noqa: E402

_JSCRIPT = '<%@ LANGUAGE="JScript" %>\n'
_VBSCRIPT = '<%@ LANGUAGE="VBScript" %>\n'


class _Docroot:
    def __init__(self):
        self.path = tempfile.mkdtemp(prefix="asppy-dates-")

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


class _EuZone(datetime.tzinfo):
    """Central European time with EU summer time (last Sunday of March/October).

    Used instead of ``zoneinfo`` because a Windows install may not ship the
    tz database; the point is the DST rule, not the zone loader.
    """

    def _summer(self, dt):
        dt = dt.replace(tzinfo=None) if dt.tzinfo is not None else dt
        start = datetime.datetime(dt.year, 3, 31)
        start -= datetime.timedelta(days=(start.weekday() + 1) % 7)
        end = datetime.datetime(dt.year, 10, 31)
        end -= datetime.timedelta(days=(end.weekday() + 1) % 7)
        return start <= dt < end

    def utcoffset(self, dt):
        return datetime.timedelta(hours=2 if self._summer(dt) else 1)

    def dst(self, dt):
        return datetime.timedelta(hours=1 if self._summer(dt) else 0)

    def tzname(self, dt):
        return "CEST" if self._summer(dt) else "CET"


class TestDaylightSaving(unittest.TestCase):
    """Item 14: the offset belongs to the date, not to the process."""

    def setUp(self):
        self._saved = builtins_date._ZONE
        builtins_date._ZONE = _EuZone()

    def tearDown(self):
        builtins_date._ZONE = self._saved

    def test_winter_and_summer_offsets_differ(self):
        status, body = render_page(_JSCRIPT + """\
            <%
            Response.Write(new Date(2020, 0, 15).getTimezoneOffset() + "|");
            Response.Write(new Date(2020, 6, 1).getTimezoneOffset());
            %>
            """)
        self.assertEqual(status, 200, body)
        # Brussels: -60 in January (UTC+1), -120 in July (UTC+2).
        self.assertEqual(body.strip(), "-60|-120")

    def test_to_string_shows_the_summer_offset(self):
        status, body = render_page(_JSCRIPT + """\
            <%
            Response.Write(new Date(2020, 6, 1, 12, 0, 0).toString());
            %>
            """)
        self.assertEqual(status, 200, body)
        self.assertRegex(body.strip(),
                         r"^Wed Jul 01 12:00:00 UTC\+0200 2020$")

    def test_default_zone_matches_the_server_clock(self):
        builtins_date._ZONE = None
        status, body = render_page(_JSCRIPT + """\
            <%
            var d = new Date(2020, 0, 15, 12, 0, 0);
            Response.Write(d.getTimezoneOffset());
            %>
            """)
        self.assertEqual(status, 200, body)
        ms = 1579089600000.0  # 2020-01-15 12:00 local time is not needed: use the page's own value
        del ms
        # Whatever the host zone is, the offset must match Python's own answer
        # for the same instant (this is what makes it follow DST on a DST host).
        # The page prints minutes west; compare with a locally computed value.
        expected = -int(builtins_date._local_offset_seconds(
            builtins_date._make_time(2020, 0, 15, 12, 0, 0, 0)) // 60)
        self.assertEqual(body.strip(), str(expected))


class TestDateParsing(unittest.TestCase):
    """Item 15: the text forms JScript accepts, and its toString()."""

    def test_accepts_us_and_iso_text(self):
        status, body = render_page(_JSCRIPT + """\
            <%
            var us = new Date("1/31/2020 3:04 PM");
            var iso = new Date("2020/01/31 10:00");
            Response.Write(us.getHours() + ":" + us.getMinutes() + "|");
            Response.Write(iso.getHours() + ":" + iso.getMinutes());
            %>
            """)
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "15:4|10:0")

    def test_parses_its_own_to_string(self):
        status, body = render_page(_JSCRIPT + """\
            <%
            var d = new Date(2020, 0, 31, 10, 5, 3);
            var again = new Date(d.toString());
            Response.Write(d.toString() + "|");
            Response.Write(again.getTime() === d.getTime() ? "same" : "different");
            %>
            """)
        self.assertEqual(status, 200, body)
        text, same = body.strip().split("|")
        self.assertRegex(text, r"^Fri Jan 31 10:05:03 UTC[+-]\d{4} 2020$")
        self.assertEqual(same, "same")

    def test_gmt_in_the_string_means_utc(self):
        status, body = render_page(_JSCRIPT + """\
            <%
            var d = new Date("Fri, 31 Jan 2020 09:05:03 GMT");
            Response.Write(d.getUTCHours() + ":" + d.getUTCMinutes() + "|" + d.getUTCDate());
            %>
            """)
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "9:5|31")

    def test_utc_offset_in_the_string(self):
        status, body = render_page(_JSCRIPT + """\
            <%
            var d = new Date("Fri Jan 31 10:05:03 UTC+0100 2020");
            Response.Write(d.getUTCHours() + ":" + d.getUTCMinutes());
            %>
            """)
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "9:5")

    def test_unparsable_text_is_nan(self):
        status, body = render_page(_JSCRIPT + """\
            <%
            Response.Write(String(new Date("not a date")));
            %>
            """)
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "NaN")


class TestAdoDates(unittest.TestCase):
    """Item 16: a date field comes back as a date, not as text."""

    PAGE = _JSCRIPT + """\
        <%
        var rs = Server.CreateObject("ADODB.Recordset");
        rs.Fields.Append("dt", 7, 8, 32);     // 7 = adDate
        rs.CursorLocation = 3;
        rs.Open();
        rs.AddNew();
        rs("dt").Value = new Date(2020, 0, 31, 10, 5, 3);
        rs.Update();
        rs.MoveFirst();
        var v = rs("dt").Value;
        Response.Write(typeof v + "|");
        var copy = new Date(v);
        Response.Write(copy.getHours() + ":" + copy.getMinutes() + ":" + copy.getSeconds() + "|");
        Response.Write((copy.getTime() === new Date(2020, 0, 31, 10, 5, 3).getTime()) ? "same" : "different");
        %>
        """

    def test_typeof_is_date(self):
        status, body = render_page(self.PAGE)
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "date|10:5:3|same")

    def test_vbscript_sees_a_date_too(self):
        status, body = render_page(_VBSCRIPT + """\
            <%
            Dim rs
            Set rs = Server.CreateObject("ADODB.Recordset")
            rs.Fields.Append "dt", 7, 8, 32
            rs.CursorLocation = 3
            rs.Open
            rs.AddNew
            rs("dt").Value = Now()
            rs.Update
            rs.MoveFirst
            Response.Write IsDate(rs("dt").Value) & "|" & TypeName(rs("dt").Value)
            %>
            """)
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "True|Date")


class TestRegexResults(unittest.TestCase):
    """Item 17: match/exec results are arrays and set the statics."""

    def test_exec_result_is_an_array(self):
        status, body = render_page(_JSCRIPT + """\
            <%
            var e = /(\\d)(x)?/.exec("a1");
            Response.Write(typeof e.join + "|" + e.join("-") + "|" + e.length + "|" + e.index);
            %>
            """)
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "function|1-1-|3|1")

    def test_match_result_is_an_array(self):
        status, body = render_page(_JSCRIPT + """\
            <%
            var m = "a1b2".match(/\\d/g);
            Response.Write(m.join("-") + "|" + m.length);
            %>
            """)
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "1-2|2")

    def test_statics_are_set(self):
        status, body = render_page(_JSCRIPT + """\
            <%
            "a1".match(/(\\d)/);
            Response.Write(RegExp.$1 + "|" + RegExp.lastMatch + "|");
            /(x)(y)/.exec("axyb");
            Response.Write(RegExp.$1 + RegExp.$2 + "|" + RegExp.index);
            %>
            """)
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "1|1|xy|1")

    def test_regex_split_drops_empty_parts(self):
        status, body = render_page(_JSCRIPT + """\
            <%
            var rx = ",a,,b,".split(/,/);
            var str = ",a,,b,".split(",");
            Response.Write(rx.length + ":" + rx.join("-") + "|");
            Response.Write(str.length + ":" + str.join("-"));
            %>
            """)
        self.assertEqual(status, 200, body)
        # A RegExp separator drops the empty parts, a string separator keeps them.
        self.assertEqual(body.strip(), "2:a-b|5:-a--b-")


class TestNumberFormatting(unittest.TestCase):
    """Item 18: JScript's rounding and radix conversion."""

    def test_to_fixed_rounds_the_decimal_text(self):
        status, body = render_page(_JSCRIPT + """\
            <%
            Response.Write((2.5).toFixed(0) + "|" + (1.005).toFixed(2) + "|" + (0.5).toFixed(0) + "|");
            Response.Write((1234.5678).toFixed(2) + "|" + (-2.5).toFixed(0));
            %>
            """)
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "3|1.01|1|1234.57|-3")

    def test_math_log_of_zero(self):
        status, body = render_page(_JSCRIPT + """\
            <%
            Response.Write(Math.log(0) + "|" + Math.log(1) + "|" + Math.log(-1));
            %>
            """)
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "-Infinity|0|NaN")

    def test_fractional_radix(self):
        status, body = render_page(_JSCRIPT + """\
            <%
            Response.Write((0.5).toString(2) + "|" + (0.75).toString(2) + "|");
            Response.Write((255).toString(16) + "|" + (-10).toString(2) + "|" + (3.5).toString(2));
            %>
            """)
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "0.1|0.11|ff|-1010|11.1")


class TestArgumentsLinkage(unittest.TestCase):
    """Item 19: arguments[i] and the parameter are one slot."""

    def test_writing_arguments_changes_the_parameter(self):
        status, body = render_page(_JSCRIPT + """\
            <%
            function f(a, b) { arguments[0] = 9; b = 7; return a + "|" + arguments[1]; }
            function g(a) { a = 5; return arguments[0]; }
            Response.Write(f(1, 2) + "|" + g(1) + "|");
            %>
            """)
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "9|7|5|")

    def test_parse_int_octal(self):
        status, body = render_page(_JSCRIPT + """\
            <%
            Response.Write(parseInt("010") + "|" + parseInt("08") + "|" + parseInt("010", 16));
            %>
            """)
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(), "8|0|16")


class TestHtmlWrappers(unittest.TestCase):
    """Item 20: String.prototype.anchor carries the name."""

    def test_anchor_uses_its_argument(self):
        status, body = render_page(_JSCRIPT + """\
            <%
            Response.Write("x".anchor("n") + "|" + "x".link("u") + "|" + "x".bold());
            %>
            """)
        self.assertEqual(status, 200, body)
        self.assertEqual(body.strip(),
                         '<a name="n">x</a>|<a href="u">x</a>|<b>x</b>')


if __name__ == "__main__":
    unittest.main()
