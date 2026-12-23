"""Engine-level tests for ASPPY's JScript implementation.

Each case is a small program; the value of its last expression is compared with
the expected result. Values are compared after ``String()`` conversion except
where a Python value is given, which lets a test pin down the exact JS value
(number vs string vs boolean).

Run:  python -m unittest discover -s tests -t .
"""

import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from ASPPY.jsscript import Runtime, run_capture as run_source  # noqa: E402
from ASPPY.jsscript.values import JSError, NULL, UNDEFINED  # noqa: E402


class JsTestCase(unittest.TestCase):
    """Shared helper: evaluate the last expression of a program."""

    def rt(self):
        return Runtime()

    def evaluate(self, source):
        return run_source(self.rt(), source)

    def check(self, source, expected, got):
        # "NaN"/"Infinity"/"-Infinity" as the expected value match the number,
        # so cases can spell the JS rendering of a non-finite result.
        if isinstance(got, float):
            if expected == "NaN" and got != got:
                return
            if expected == "Infinity" and got == float("inf"):
                return
            if expected == "-Infinity" and got == float("-inf"):
                return
        if expected == "undefined" and got is UNDEFINED:
            return
        if expected == "null" and got is NULL:
            return
        if isinstance(expected, float) and isinstance(got, int) and not isinstance(got, bool):
            got = float(got)
        self.assertEqual(got, expected, "source: %s" % source)

    def assertExpr(self, source, expected):
        self.check(source, expected, self.evaluate(source))

    def assertAll(self, cases):
        rt = self.rt()
        for source, expected in cases:
            self.check(source, expected, run_source(rt, source))


class TestLiteralsAndOperators(JsTestCase):
    CASES = [
        ("1 + 2 * 3", 7.0),
        ("(1 + 2) * 3", 9.0),
        ("10 / 4", 2.5),
        ("7 % 3", 1.0),
        ("-7 % 3", -1.0),
        ("2 % -3", 2.0),
        ('"a" + 1 + 2', "a12"),
        ('1 + 2 + "a"', "3a"),
        ('"3" * "4"', 12.0),
        ('+"3"', 3.0),
        ('-true', -1.0),
        ("1e3", 1000.0),
        ("0x1f", 31.0),
        ("010", 8.0),
        ("0.1 + 0.2", 0.30000000000000004),
        ("1 / 0", "Infinity"),
        ("-1 / 0", "-Infinity"),
        ("0 / 0", "NaN"),
        ("1 / -0", "-Infinity"),
        ("5 & 3", 1.0),
        ("5 | 3", 7.0),
        ("5 ^ 3", 6.0),
        ("~5", -6.0),
        ("1 << 31", -2147483648.0),
        ("-1 >>> 0", 4294967295.0),
        ("8 >> 1", 4.0),
        ('typeof "x"', "string"),
        ("typeof 1", "number"),
        ("typeof true", "boolean"),
        ("typeof undefined", "undefined"),
        ("typeof null", "object"),
        ("typeof function () {}", "function"),
        ("void 0", "undefined"),
        ("1, 2, 3", 3.0),
        ("true ? \"y\" : \"n\"", "y"),
        ("0 ? \"y\" : \"n\"", "n"),
        ("null || \"d\"", "d"),
        ("\"\" && \"x\"", ""),
        ("null == undefined", True),
        ("null === undefined", False),
        # null/undefined equal only each other (ES3 11.9.3) - the type-group
        # shortcut must not swallow this pair.
        ("null == null", True),
        ("undefined == undefined", True),
        ("null == 0", False),
        ("null == \"\"", False),
        ("undefined == 0", False),
        ("(function(){ var n = null; return n == null; })()", True),
        ("NaN == NaN", False),
        ("0 == \"\"", True),
        ("0 === \"\"", False),
        ("[1] == 1", True),
        ("[] == \"\"", True),
        ("\"\\u0445\"", "\u0445"),
        ("'single'", "single"),
        ("\"a\\tb\".length", 3.0),
        ("\"\\x41\\x42\"", "AB"),
        ("\"line\\\ncont\"", "linecont"),
    ]

    def test_operators(self):
        self.assertAll(self.CASES)


class TestStatements(JsTestCase):
    def test_for_loop(self):
        self.assertExpr("var s = 0; for (var i = 0; i < 5; i++) s += i; s", 10.0)

    def test_while_and_do(self):
        self.assertExpr("var i = 0; while (i < 3) i++; i", 3.0)
        self.assertExpr("var j = 0; do { j++; } while (j < 3); j", 3.0)

    def test_break_continue(self):
        src = "var s = ''; for (var i = 0; i < 5; i++) { if (i == 1) continue; if (i == 4) break; s += i; } s"
        self.assertExpr(src, "023")

    def test_labelled_break(self):
        src = ("var out = ''; outer: for (var i = 0; i < 3; i++) {"
               " for (var j = 0; j < 3; j++) { if (j == 1) continue outer;"
               " if (i == 2) break outer; out += i + ':' + j + ' '; } } out")
        self.assertExpr(src, "0:0 1:0 ")

    def test_for_in(self):
        self.assertExpr("var ks = []; for (var k in {a: 1, b: 2}) ks.push(k); ks.sort().join('')", "ab")

    def test_for_each(self):
        self.assertExpr("var v = []; for each (var x in [7, 8]) v.push(x); v.join(',')", "7,8")
        self.assertExpr(
            "var d = {a: 1, b: 2}; var s = 0; for each (var x in d) s += x; s", 3.0)

    def test_switch(self):
        src = ("function f(n) { switch (n) { case 1: return 'one';"
               " case 2: case 3: return 'few'; default: return 'many'; } }"
               " f(2) + f(9) + f(1)")
        self.assertExpr(src, "fewmanyone")

    def test_try_catch_finally(self):
        self.assertExpr("var o = []; try { o.push(1); throw new Error('x'); }"
                        " catch (e) { o.push(2); } finally { o.push(3); } o.join('')", "123")

    def test_finally_overrides_return(self):
        src = ("function f() { try { return 'a'; } finally { } } f()"
               if False else
               "function g() { try { throw 1; } finally { return 'f'; } } g()")
        self.assertExpr(src, "f")

    def test_switch_fallthrough_and_default(self):
        src = ("var s = ''; switch (5) { case 1: s += 'a'; default: s += 'd'; break;"
               " case 2: s += 'b'; } s")
        self.assertExpr(src, "d")

    def test_with(self):
        self.assertExpr("var o = {x: 5}; var y; with (o) { y = x; } y", 5.0)


class TestFunctions(JsTestCase):
    def test_declaration_and_expression(self):
        self.assertExpr("function f(a) { return a * 2; } f(4)", 8.0)
        self.assertExpr("var f = function (a) { return a + 1; }; f(1)", 2.0)

    def test_closure_counter(self):
        src = ("function counter() { var n = 0; return function () { return ++n; }; }"
               " var c = counter(); c(); c(); c()")
        self.assertExpr(src, 3.0)

    def test_recursion(self):
        self.assertExpr("function f(n) { return n <= 1 ? 1 : n * f(n - 1); } f(6)", 720.0)

    def test_named_function_expression(self):
        self.assertExpr("var f = function g(n) { return n ? g(n - 1) + 1 : 0; }; f(3)", 3.0)

    def test_arguments(self):
        self.assertExpr("function f() { return arguments.length + arguments[0]; } f(5, 9)", 7.0)

    def test_call_apply_bind(self):
        self.assertExpr("function f(a, b) { return this.v + a + b; }"
                        " f.call({v: 1}, 2, 3) + f.apply({v: 1}, [2, 3])", 12.0)
        self.assertExpr("function f(a) { return this.v + a; } f.bind({v: 10})(1)", 11.0)

    def test_length_and_prototype(self):
        self.assertExpr("function f(a, b, c) {} f.length", 3.0)
        self.assertExpr("function F() {} F.prototype.x = 1; (new F()).x", 1.0)
        self.assertExpr("function F() {} (new F()).constructor === F", True)

    def test_new_and_instanceof(self):
        src = ("function P(x) { this.x = x; } P.prototype.get = function () { return this.x; };"
               " var p = new P(9); p.get() + (p instanceof P)")
        self.assertExpr(src, 10.0)

    def test_constructor_returning_object(self):
        self.assertExpr("function F() { this.a = 1; return {b: 2}; } (new F()).b", 2.0)

    def test_eval(self):
        self.assertExpr("eval('1 + 2')", 3.0)
        self.assertExpr("var x = 1; eval('x = 5'); x", 5.0)

    def test_eval_syntax_error_is_catchable(self):
        src = ("var ok; try { eval('1+'); } catch (e) { ok = e instanceof SyntaxError; } ok")
        self.assertExpr(src, True)

    def test_too_deep_recursion_raises(self):
        with self.assertRaises(JSError):
            self.evaluate("function f() { return f(); } f()")


class TestObjects(JsTestCase):
    def test_object_literal_and_access(self):
        self.assertExpr("var o = {a: 1, 'b c': 2, 3: 4}; o['b c'] + o[3] + o.a", 7.0)
        self.assertExpr("var o = {a: 1}; o.a = 2; delete o.a; 'a' in o", False)

    def test_prototype_chain(self):
        self.assertExpr("var p = {x: 1}; var c = Object.create(p); c.x", 1.0)

    def test_has_own_property(self):
        self.assertExpr("var p = {x: 1}; var c = Object.create(p);"
                        " c.hasOwnProperty('x') + ',' + ('x' in c)", "false,true")

    def test_object_keys(self):
        self.assertExpr("Object.keys({a: 1, b: 2}).sort().join(',')", "a,b")

    def test_to_string(self):
        self.assertExpr("({}).toString()", "[object Object]")
        self.assertExpr("[1,2].toString()", "1,2")
        self.assertExpr("String(null)", "null")
        self.assertExpr("String(undefined)", "undefined")

    def test_value_of(self):
        self.assertExpr("var o = {valueOf: function () { return 5; }}; o + 1", 6.0)


class TestArrays(JsTestCase):
    def test_basic(self):
        self.assertExpr("[1, 2, 3].length", 3.0)
        self.assertExpr("[1, 2, 3].join('-')", "1-2-3")
        self.assertExpr("new Array(3).length", 3.0)
        self.assertExpr("Array(1, 2).join('')", "12")

    def test_mutators(self):
        self.assertExpr("var a = [1]; a.push(2, 3); a.pop() + a.length", 5.0)
        self.assertExpr("var a = [1, 2, 3]; a.shift(); a.join('')", "23")
        self.assertExpr("var a = [2, 3]; a.unshift(1); a.join('')", "123")
        self.assertExpr("var a = [1, 2, 3, 4]; a.splice(1, 2).join(',')", "2,3")
        self.assertExpr("var a = [1, 2, 3]; a.reverse().join('')", "321")

    def test_accessors(self):
        self.assertExpr("[1, 2, 3, 4].slice(1, 3).join(',')", "2,3")
        self.assertExpr("[1, 2, 3].concat([4, [5]]).length", 5.0)
        self.assertExpr("[3, 1, 10].sort().join(',')", "1,10,3")
        self.assertExpr("[3, 1, 10].sort(function (a, b) { return a - b; }).join(',')", "1,3,10")

    def test_iteration_helpers(self):
        self.assertExpr("[1, 2, 3].map(function (x) { return x * 2; }).join(',')", "2,4,6")
        self.assertExpr("[1, 2, 3, 4].filter(function (x) { return x % 2 === 0; }).join(',')", "2,4")
        self.assertExpr("[1, 2, 3].reduce(function (a, b) { return a + b; }, 0)", 6.0)
        self.assertExpr("[1, 2, 3].reduceRight(function (a, b) { return a - b; })", 0.0)
        self.assertExpr("[1, 2].some(function (x) { return x > 1; })", True)
        self.assertExpr("[1, 2].every(function (x) { return x > 1; })", False)

    def test_holes(self):
        self.assertExpr("var a = [1, 2, 3]; delete a[1]; a.length + ',' + (1 in a)", "3,false")
        self.assertExpr("var a = new Array(3); a.join('x')", "xx")

    def test_is_array_and_index_of(self):
        self.assertExpr("Array.isArray([]) + ',' + Array.isArray('x')", "true,false")
        self.assertExpr("[1, 2, 3].indexOf(2)", 1.0)


class TestStrings(JsTestCase):
    def test_basic_methods(self):
        self.assertAll([
            ('"abc".charAt(1)', "b"),
            ('"abc".charCodeAt(0)', 97.0),
            ('String.fromCharCode(65, 66)', "AB"),
            ('"abcdef".substring(2, 4)', "cd"),
            ('"abcdef".substr(2, 3)', "cde"),
            ('"abcdef".slice(-2)', "ef"),
            ('"  x  ".trim()', "x"),
            ('"a".concat("b", "c")', "abc"),
            ('"abcabc".indexOf("c")', 2.0),
            ('"abcabc".lastIndexOf("c")', 5.0),
            ('"a,b,,c".split(",").length', 4.0),
            # IIS drops empty parts when the separator is a RegExp (a string
            # separator keeps them, see the "a,b,,c" case above).
            ('"a1b2".split(/\\d/).join("-")', "a-b"),
            ('"A".localeCompare("B") < 0', True),
        ])

    def test_replacements(self):
        self.assertAll([
            ('"hello".replace("l", "L")', "heLlo"),
            ('"hello".replace(/l/g, "L")', "heLLo"),
            ('"john smith".replace(/(\\w+)\\s(\\w+)/, "$2 $1")', "smith john"),
            ('"abc".replace(/b/, "[$&]")', "a[b]c"),
            ('"abc".replace(/b/, "[$`]")', "a[a]c"),
            ('"abc".replace(/b/, "[$\']")', "a[c]c"),
            ('"x".replace(/x/, "$$")', "$"),
            ('"a1".replace(/\\d/, function (m) { return "<" + m + ">"; })', "a<1>"),
        ])

    def test_case_and_html_wrappers(self):
        self.assertExpr('"abc".toUpperCase()', "ABC")
        self.assertExpr('"ABC".toLowerCase()', "abc")
        self.assertExpr('"abc".bold().indexOf("<b>") === 0', True)
        self.assertExpr('"abc".link("x")', '<a href="x">abc</a>')


class TestRegExp(JsTestCase):
    def test_exec_groups(self):
        self.assertExpr('/(\\d+)-(\\d+)/.exec("12-34")[2]', "34")
        self.assertExpr('/(\\d+)-(\\d+)/.exec("12-34").index', 0.0)

    def test_global_lastindex(self):
        src = ("var re = /(\\d+)/g; var a = re.exec('1 22'); var b = re.exec('1 22');"
               " a[1] + '/' + b[1] + '/' + re.lastIndex")
        self.assertExpr(src, "1/22/4")

    def test_flags_and_source(self):
        self.assertExpr("var r = /a/gi; r.global + ',' + r.ignoreCase + ',' + r.source", "true,true,a")
        self.assertExpr("new RegExp('^ab+$').test('abbb')", True)

    def test_test_and_compile(self):
        self.assertExpr("var r = /a/; r.test('A')", False)
        self.assertExpr("var r = /a/; r.compile('b', 'i'); r.test('B')", True)

    def test_match(self):
        self.assertExpr('"2026-12-23".match(/\\d+/g).join("/")', "2026/12/23")
        self.assertExpr('"aaa".match(/b/) === null', True)


class TestNumbers(JsTestCase):
    def test_parse(self):
        self.assertAll([
            ('parseInt("42px")', 42.0),
            ('parseInt("0x1f")', 31.0),
            ('parseInt("1f", 16)', 31.0),
            # JScript kept the octal rule for a leading 0 when no radix is given:
        # "010" is 8 and "08" is 0 (the parse stops at the 8). ES5 differs.
        ('parseInt("08")', 0.0),
        ('parseInt("010")', 8.0),
            ('parseInt("z", 36)', 35.0),
            ('parseFloat("3.14abc")', 3.14),
            ('parseFloat(".5")', 0.5),
            ('isNaN(NaN)', True),
            ('isNaN("123")', False),
            ('isFinite("abc")', False),
            ('Number("12")', 12.0),
            ('Number("")', 0.0),
            ('Number("x")', "NaN"),            ('Number(true)', 1.0),
            ('Number(null)', 0.0),
            ('+undefined', "NaN"),
        ])

    def test_formatting(self):
        self.assertAll([
            ('(255).toString(16)', "ff"),
            ('(255).toString(2)', "11111111"),
            # JScript rounds the decimal text, so 1.005 -> "1.01" (ES5, looking
            # at the exact binary value, would say "1.00").
            ('(1.005).toFixed(2)', "1.01"),
            ('(2.5).toFixed(0)', "3"),
            ('(0.5).toString(2)', "0.1"),
            ('(1234.5678).toFixed(1)', "1234.6"),
            ('(12345).toExponential(2)', "1.23e+4"),
            ('(1234.5678).toPrecision(3)', "1.23e+3"),
            ('(0.0001234).toPrecision(2)', "0.00012"),
            ('(0.0000001).toString()', "1e-7"),
            ('(1e21).toString()', "1e+21"),
            ('(1e20).toString()', "100000000000000000000"),
            ('(-1.5e-7).toString()', "-1.5e-7"),
            ('(0.000001).toString()', "0.000001"),
        ])

    def test_math(self):
        self.assertAll([
            ('Math.max(1, 5, 3)', 5.0),
            ('Math.min(1, 5, 3)', 1.0),
            ('Math.round(2.5)', 3.0),
            ('Math.round(-2.5)', -2.0),
            ('Math.floor(-1.5)', -2.0),
            ('Math.ceil(-1.5)', -1.0),
            ('Math.abs(-3)', 3.0),
            ('Math.pow(2, 10)', 1024.0),
            ('Math.sqrt(16)', 4.0),
            ('Math.round(Math.PI * 10000) / 10000', 3.1416),
            ('typeof Math.random()', "number"),
        ])


class TestDate(JsTestCase):
    def test_components(self):
        src = ("var d = new Date(Date.UTC(2026, 11, 23, 10, 30, 45));"
               " d.getUTCFullYear() + ',' + d.getUTCMonth() + ',' + d.getUTCDate() + ',' + d.getUTCHours()")
        self.assertExpr(src, "2026,11,23,10")

    def test_string_forms(self):
        self.assertExpr("new Date(Date.UTC(2026, 11, 23, 10, 30, 45)).toUTCString()",
                        "Wed, 23 Dec 2026 10:30:45 GMT")
        self.assertExpr("new Date(0).toISOString()", "1970-01-01T00:00:00.000Z")
        self.assertExpr("JSON.stringify(new Date(0))", '"1970-01-01T00:00:00.000Z"')
        self.assertExpr("JSON.stringify(new Date(NaN))", "null")

    def test_parse_and_utc(self):
        self.assertExpr('Date.parse("2026-12-23T00:00:00Z")', 1797984000000.0)
        self.assertExpr("Date.UTC(1970, 0, 2)", 86400000.0)
        self.assertExpr("new Date(86400000 * 3).getUTCDate()", 4.0)

    def test_month_overflow(self):
        self.assertExpr("var d = new Date(2026, 0, 31); d.setMonth(1); d.getMonth() + '/' + d.getDate()",
                        "2/3")

    def test_arithmetic(self):
        self.assertExpr("new Date(2026, 0, 2) - new Date(2026, 0, 1)", 86400000.0)
        self.assertExpr("new Date(NaN).toString()", "NaN")


class TestJSON(JsTestCase):
    def test_stringify(self):
        self.assertExpr('JSON.stringify({a: 1, b: [1, 2, {c: true}], d: "x\\"y", e: null})',
                        '{"a":1,"b":[1,2,{"c":true}],"d":"x\\"y","e":null}')
        self.assertExpr("JSON.stringify({x: undefined, y: 1})", '{"y":1}')
        self.assertExpr("JSON.stringify([undefined, 1])", "[null,1]")
        self.assertExpr('JSON.stringify({a: 1}, null, 2)', '{\n  "a": 1\n}')
        self.assertExpr("JSON.stringify(1e21)", "1e+21")
        self.assertExpr('JSON.stringify("q")', '"q"')

    def test_parse(self):
        self.assertExpr('JSON.parse(\'{"n":1.5,"s":"t","b":false,"z":null,"arr":[1,2]}\').arr.length', 2.0)
        self.assertExpr('JSON.parse(\'{"a":1}\', function (k, v) '
                        '{ return typeof v === "number" ? v * 10 : v; }).a', 10.0)
        self.assertExpr('JSON.parse("[1,2,3]").length', 3.0)

    def test_circular_throws(self):
        src = ("var o = {}; o.self = o; var ok;"
               " try { JSON.stringify(o); ok = 'no'; } catch (e) { ok = e instanceof TypeError; } ok")
        self.assertExpr(src, True)


class TestGlobals(JsTestCase):
    def test_encoding(self):
        self.assertExpr('encodeURIComponent("a b&c")', "a%20b%26c")
        self.assertExpr('decodeURIComponent("a%20b")', "a b")
        self.assertExpr('encodeURI("http://a/b c")', "http://a/b%20c")
        self.assertExpr('escape("a b")', "a%20b")
        self.assertExpr('unescape("a%20b")', "a b")

    def test_script_engine(self):
        self.assertExpr("typeof ScriptEngine()", "string")
        self.assertExpr("ScriptEngineMajorVersion() >= 5", True)

    def test_error_objects(self):
        self.assertExpr("new Error('m').message", "m")
        self.assertExpr("new TypeError('m') instanceof Error", True)
        self.assertExpr("typeof RangeError", "function")

    def test_enumerator(self):
        # item() reports the CURRENT entry; moveNext() advances.
        self.assertExpr("var e = new Enumerator([1, 2]); e.moveFirst(); e.item() + e.item()", 2.0)
        self.assertExpr("var e = new Enumerator([1, 2]); e.moveFirst(); e.moveNext(); e.item()", 2.0)
        self.assertExpr("var e = new Enumerator([1]); e.moveFirst(); e.moveNext(); e.atEnd()", True)

    def test_vbarray(self):
        # Com-pages wrap SAFEARRAYs to get JScript-loopable data back.
        self.assertExpr("var a = new VBArray([10, 20, 30]); a.dimensions()", 1.0)
        self.assertExpr("var a = new VBArray([10, 20, 30]); a.lbound() + '|' + a.ubound()", "0|2")
        self.assertExpr("new VBArray([10, 20, 30]).getItem(1)", 20.0)
        self.assertExpr("new VBArray([10, 20, 30]).toArray().join('-')", "10-20-30")
        self.assertExpr("new VBArray([]).ubound()", -1.0)
        self.assertExpr("var m = new VBArray([[1, 2], [3, 4]]); m.dimensions() + '/' + m.ubound(1) + '/' + m.getItem(1, 0)",
                        "2/1/3")
        self.assertExpr("new VBArray([[1, 2], [3, 4]]).toArray()[1][1]", 4.0)

    def test_vbarray_out_of_range(self):
        rt = self.rt()
        with self.assertRaises(JSError):
            run_source(rt, "new VBArray([1]).getItem(5)")


if __name__ == "__main__":
    unittest.main()
