# JScript pages in ASPPY

Classic ASP pages are not always VBScript. `<%@ LANGUAGE="JScript" %>` (or JScript
inside `<script runat="server">`) is common in older sites, and IIS ships a JScript
engine for exactly that. Upstream ASPPY only ran VBScript: a page that asked for
JScript was compiled as VBScript and failed on the first `var`.

This fork adds a **complete JScript engine written in pure Python** and wires it
into the existing ASP pipeline, so one page - and one application - can mix
VBScript and JScript, share the ASP intrinsics, and call each other's functions.

> **Status: experimental.** The engine passes its own suite and the VBScript
> demo site, but it has not seen the range of real-world JScript sites that the
> VBScript side has. Treat it as a preview: expect gaps, and please open an issue
> with the smallest page that reproduces one.

```asp
<%@ LANGUAGE="JScript" %>
<%
var total = 0;
for (var i = 1; i <= 10; i++) { total += i; }
Response.Write("1..10 = " + total);          // 1..10 = 55
%>
```

Nothing else changes: `asppy 127.0.0.1 8080 www` serves both languages from the
same docroot, with the same `Request` / `Response` / `Session` / `Application` /
`Server` objects.

---

## Selecting the language

| Where | How | Notes |
|---|---|---|
| Whole page | `<%@ LANGUAGE="JScript" %>` | `JavaScript` and `JS` are accepted aliases. Without a directive the page is VBScript, as on IIS. |
| One block | `<script runat="server" language="JScript"> … </script>` | `LANGUAGE` is required on a server-side block, like IIS. Runs where it stands when its language is the page's own, and before all inline code when it is the other language (see below). |
| External block | `<script runat="server" language="JScript" src="inc/lib.js">` | Path is relative to the page, or to the docroot when it starts with `/`. |
| Included file | `<!--#include file="x.inc" -->` | `#include` is textual, so a fragment without its own directive compiles in the **includer's** language. |

Inline `<%= expr %>` expressions use the page language too. `<%@ LCID %>` and
`<%@ CODEPAGE %>` apply to JScript pages exactly as they do to VBScript ones.

A page that mixes languages is split into one compilation unit per language. The
order is the one IIS uses: a `<script runat="server">` block written in the
**other** language runs before all inline code, while a block in the page's own
language runs in document order with it.

```asp
<%@ LANGUAGE="VBScript" %>
<% Response.Write "inline|" %>
<script runat="server" language="VBScript">
Response.Write "own language block|"
</script>
```
```text
inline|own language block|
```

Give that same block `language="JScript"` (and JScript syntax) and it runs first,
before the inline code: `own language block|inline|`. Declarations still hoist
across the page, so a function defined in a later block is callable from earlier
code (functions and `Dim` names are declared at compile time, exactly as IIS
does).

```asp
<%@ LANGUAGE="VBScript" %>
<% Response.Write "vb first|" %>
<script runat="server" language="JScript">
function JsTwice(x) { return x * 2; }
</script>
<% Response.Write "vb can call js: " & JsTwice(21) %>
```

Both engines share one global scope, so a JScript block can call a VBScript
`Function` and vice versa; values are converted on the way through
(`Null` ↔ `null`, `Empty` ↔ `undefined`, arrays ↔ arrays, `Request`/`Response`
objects are the same objects).

## What the engine implements

The target is **ECMAScript 3 plus the ES5 and Microsoft extensions that Windows-era
ASP pages actually use** - the same surface IIS's JScript 5.8 exposes.

**Language core:** var/function declarations with hoisting, function and `new`
expressions, closures, `this`, prototypes and the `prototype`/`constructor`
pair, `arguments`, `try`/`catch`/`finally`, `throw`, `switch`, labelled
statements and `break`/`continue` labels, `for`, `for…in`, `for each…in`,
`while`, `do…while`, `with`, comma and conditional operators, full operator
precedence and coercion rules (`==` vs `===`, `+` vs `-`, `-0`, `NaN`,
`Infinity`), `typeof`, `instanceof`, `delete`, `void`, getters-free plain
objects, and correct `this` binding for method calls.

**Built-in objects:**

| Object | Members |
|---|---|
| `Object` | `keys`, `hasOwnProperty`, `isPrototypeOf`, `propertyIsEnumerable`, `toString`, `toLocaleString`, `valueOf` |
| `Function` | `call`, `apply`, `bind`, `toString` |
| `Array` | `isArray`, `concat`, `join`, `pop`, `push`, `reverse`, `shift`, `unshift`, `slice`, `splice`, `sort` (with comparator), `indexOf`, `lastIndexOf`, `every`, `some`, `forEach`, `map`, `filter`, `reduce`, `reduceRight`, `toString`, `toLocaleString` |
| `String` | `charAt`, `charCodeAt`, `concat`, `indexOf`, `lastIndexOf`, `localeCompare`, `match`, `replace` (with `$1…$9`, `$&`, and a function replacer), `search`, `slice`, `split` (string or RegExp, limit), `substr`, `substring`, `toLowerCase`, `toUpperCase`, `toLocaleLowerCase`, `toLocaleUpperCase`, `trim`, `valueOf`, and the HTML wrappers (`anchor`, `big`, `blink`, `bold`, `fixed`, `fontcolor`, `fontsize`, `italics`, `link`, `small`, `strike`, `sub`, `sup`) |
| `Number` | `toString` (with radix), `toFixed`, `toExponential`, `toPrecision`, `toLocaleString`, `valueOf` |
| `Boolean` | `toString`, `valueOf` |
| `Math` | `abs`, `acos`, `asin`, `atan`, `atan2`, `ceil`, `cos`, `exp`, `floor`, `log`, `max`, `min`, `pow`, `random`, `round`, `sin`, `sqrt`, `tan` and the constants |
| `RegExp` | `exec`, `test`, `compile`, `toString`, `lastIndex`, and the ES3 flag semantics (`g`, `i`, `m`) |
| `Date` | all `get`/`set` pairs in local and UTC form, `getTime`, `getTimezoneOffset`, `parse`, `UTC`, `toString`, `toUTCString`, `toGMTString`, `toDateString`, `toTimeString`, `toLocaleString`, `toLocaleDateString`, `toLocaleTimeString`, `toISOString`, `toJSON`, `valueOf` |
| `Error` family | `Error`, `EvalError`, `RangeError`, `ReferenceError`, `SyntaxError`, `TypeError`, `URIError` with `name`, `message`, `toString` |
| Globals | `parseInt`, `parseFloat`, `isNaN`, `isFinite`, `eval`, `encodeURI`, `encodeURIComponent`, `decodeURI`, `decodeURIComponent`, `escape`, `unescape`, `NaN`, `Infinity`, `undefined` |
| `JSON` | `parse` (reviver), `stringify` (replacer, indent, `toJSON`) |
| Microsoft-specific | `Enumerator` (COM-style `atEnd`/`item`/`moveFirst`/`moveNext`), `VBArray` (`dimensions`, `lbound`, `ubound`, `getItem`, `toArray`), `ActiveXObject`/`GetObject` → `Server.CreateObject`, `ScriptEngine`, `ScriptEngineMajorVersion`, `ScriptEngineMinorVersion`, `ScriptEngineBuildVersion` |

## Classic ASP behaviour that matters

* **Collections enumerate keys.** `new Enumerator(Request.Form)` yields field
  names, not values, because For Each over a COM collection walks keys.
* **`obj("name") = value` works.** `Session("k") = 1`, `Application("k") = 1`
  and `Response.Cookies("k") = "v"` assign through the default member, as in IIS.
* **`Response.LCID` / `Response.CodePage`** are honoured for JScript pages, and
  `<%@ LCID %>` / `<%@ CODEPAGE %>` are applied before the page runs.
* **Errors look like IIS.** A JScript failure renders the IIS error page with the
  engine that failed, the COM error number and the **line of the .asp file**, not
  of generated code:

  ```text
  Microsoft JScript runtime error '800a1391'
  'missingName' is undefined
  /page.asp, line 2
  var x = missingName + 1;
  ---------^
  ```

  Syntax errors report `Microsoft JScript compilation error` with the same line
  mapping. Compile errors in a `src=` block name the missing file.
* **ASP and COM failures are catchable.** `try { Server.CreateObject("No.Such") }
  catch (e) {}` keeps the page alive, as on IIS; `e.number` carries the
  Windows error number (`-2147221005` for an unknown ProgID, `-2146823279` for
  an undefined variable) and `e.description` the text. `new Error(5, "d")` sets
  that number and message, while `new Error("m")` leaves `number` undefined.
* **`Session("n")++` and `Session("n") += 1` compile.** The compound and
  increment forms work on a default-member target, not just plain assignment.
* **Objects survive a collection round trip.** `Session("o") = {x: 5}` reads
  back with its properties (and keeps JScript types, so a stored `true` is
  `true`, not `-1`), for `Application` and `Scripting.Dictionary` too.
* **`Dictionary.Keys()` / `.Items()` are callable** and return arrays; reading
  them without the call still works.
* **`parseInt` keeps the JScript octal rule**: `parseInt("010")` is 8 and
  `parseInt("08")` is 0, while `parseInt("010", 16)` is 16.
* **Each language sees the other's values, not opaque wrappers.** VBScript can
  read members of a JScript object or array - `shared.n`, `mk().length` - and
  call a JScript function, so error 438 and error 450 do not happen on a mixed
  page:

  ```asp
  <script runat="server" language="JScript">
  var shared = {n: 5, twice: function (x) { return x * 2; }};
  function mk() { return [10, 20]; }
  </script>
  <% Response.Write shared.n & "|" & shared.twice(4) & "|" & mk()(1) & "|" & mk().length %>
  ```
  ```text
  5|8|20|2
  ```
* **A JScript call refreshes what VBScript sees.** After a VB-called JScript
  function assigns a global (`function bump() { counter++; }`), the new value is
  published back before the next VBScript statement reads it.
* **`Response.Write` follows VARIANT rules.** A JScript array writes as its
  elements `1,2` (not `VBArray(ubs=[1])`), and booleans write `True` / `False` -
  the same text VBScript writes - while `null` and `undefined` write nothing.
* **`Response.End()` stops the page, `finally` blocks included.** The abort
  unwinds straight to the response (IIS behaviour); a `try { … } finally { … }`
  around the call does not run its `finally`, and neither does one around
  `Server.Transfer`.
* **The time zone offset belongs to the date, not to the process.**
  `new Date(2020, 6, 1).getTimezoneOffset()` in Brussels is -120 and in January
  -60, because summer time is resolved for the instant being asked about - the
  same value IIS reports. `Date.toString()` reads
  `Fri Jan 31 10:05:03 UTC+0100 2020`, and `toUTCString()` /
  `toGMTString()` / `toLocaleString()` keep their separate forms.
* **`new Date()` parses what JScript parses**: `"1/31/2020 3:04 PM"`,
  `"2020/01/31 10:00"`, `"Fri Jan 31 10:05:03 UTC+0100 2020"` (its own
  `toString()` output), `"Fri, 31 Jan 2020 09:05:03 GMT"` and a trailing
  `GMT`, `UTC`, `Z` or `±HHMM` offset. Text with an explicit offset keeps that
  offset, so `new Date("Fri, 31 Jan 2020 09:05:03 GMT").getUTCHours()` is 9
  whatever the server zone is.
* **An ADO date field is a date, not a string.** With an `adDate` column
  (`Fields.Append "dt", 7, 8, 32`) `typeof rs("dt").Value` is `"date"` and its
  `toString()` is the local date text, so `new Date(rs("dt"))` copies it.
  VBScript side it is still a `Date` (`IsDate` is `True`, `TypeName` is
  `"Date"`).
* **`match()` and `exec()` return real arrays.** `join`, `length` and `index`
  work, and the statics are set: `RegExp.$1…$9`, `lastMatch`, `leftContext`,
  `rightContext` and `index`. An unmatched optional group is an empty string,
  as on IIS.
* **`split` differs by separator type**: a RegExp separator drops the empty
  parts (`",a,,b,".split(/,/)` has 2 elements), while a string separator keeps
  them (`",a,,b,".split(",")` has 5).
* **Numbers keep JScript's text rules**: `(2.5).toFixed(0)` is `"3"` and
  `(1.005).toFixed(2)` is `"1.01"` (rounded on the decimal text, not on the
  binary value), `(0.5).toString(2)` is `"0.1"`, and `Math.log(0)` is
  `-Infinity`.
* **`arguments` is linked to the parameters.** `arguments[0] = 9` changes the
  first parameter and `b = 7` shows through `arguments[1]`, for the arguments
  that were actually passed.
* **`"x".anchor("n")` is `'<a name="n">x</a>'`** - the argument is the name
  attribute, like `link()` puts its argument in `href`.

## Known differences

| Area | Behaviour here | IIS |
|---|---|---|
| Language level | ES3 + the ES5/MS pieces above; no `let`/`const`, arrow functions, classes, modules, generators, or strict mode | JScript 5.8 is also pre-ES5, so this matches |
| Empty values | An unset `Application("k")` / `Session("k")` is `undefined`, so `Application("k") + 1` is `NaN` | Same trap; initialise counters first |
| `VBArray` over a multi-valued field | `Request.Form("f")` is a String object whose `Count`/`Item` give the parts, so `new VBArray(...)` sees one element | Returns the SAFEARRAY of values |
| `Document`/`Window` objects | Not provided (they are browser, not server, objects) | Same |
| `$`-scoped JScript extensions (E4X, `Array.observe`, …) | Not implemented | JScript 5.8 has E4X; ASP pages rarely use it |
| Extras the engine keeps | `JSON`, `Object.keys`, `Array.isArray`/`indexOf`/`map`/`forEach`/`every`/`some`/`filter`/`reduce`, `String.trim`, `Function.bind`, `toISOString` | JScript 5.8 predates ES5 and has none of these. Code that *tests* for them (`if (typeof JSON == "object")`) takes a different branch here than on IIS; code that just uses them works on this server and would fail on IIS |

### Collections and ADO from JScript

The COM objects behave the way they do on IIS, which is not always the way they
behave in VBScript:

```javascript
Request.QueryString("id")        // String object: typeof "object"
Request.QueryString("id").Count  // 2 - one value per ?id=
Request.QueryString("id").Item(1)// "7" (1-based), and ("id")(1) works too
Request.QueryString("id").Item   // the item itself, not a function
String(Request.QueryString("id"))// "7, 8" - values joined with ", "
Request.QueryString("id") + "!"  // "7, 8!" - the item converts to its text

var q = Request.QueryString("x");// a key that is in no collection
typeof q                         // "object"  - an empty item, not undefined
q.Count                          // 0
String(q)                        // "undefined"
q == null                        // false, and q == undefined is false too
new Enumerator(Request.QueryString("id"))  // walks "7", "8" (the values)
Request.QueryString(1)           // positional: the first key's item
Request("x")                     // same shape across QueryString/Form/Cookies

var rs = conn.Execute("SELECT name, qty, note FROM t");
rs("name").Value        // "alpha"  - rs("f") is the ADO Field, as on IIS
rs("name") + ""         // "alpha"  - the field's default member is Value
rs("qty") + 1           // 4        - arithmetic uses that member
rs("note").Value        // null     - a NULL column reads as null
rs("note") == null      // false    - the Field object is not null ...
rs("note").Value == null// true     -  ... its Value is
```

VBScript is untouched by all of this: `rs("name")`, `Request.QueryString("id")`
and `IsNull(rs("note"))` keep their usual meanings.


If a page depends on one of these, open an issue with the smallest page that
reproduces it - the engine is small enough that gaps are usually cheap to close.

## Tests

Everything below runs offline, with no IIS and no COM:

```bash
python -m unittest discover -s tests -t .      # engine + page + regression suites
asppy-check www_jscript                        # render every JScript demo page
asppy-check www_test                           # the upstream VBScript demo site
```

A couple of `www_test` pages exercise the optional extras (MSXML/`lxml`,
`fpdf2`). On a bare `pip install -e .` those pages are skipped with a message
instead of failing; `pip install -e ".[all]"` renders the full site and the
suite then reports 152 tests OK with nothing skipped.

| Layer | File | What it pins down |
|---|---|---|
| Engine | `tests/test_jscript_engine.py` | ~60 cases over operators, statements, functions, objects, arrays, strings, RegExp, numbers, Date, JSON, globals, `Enumerator`, `VBArray` |
| IIS dates/numbers | `tests/test_iis_dates_numbers.py` | 20 cases over DST offsets and `Date.toString()`/parsing, ADO `adDate` fields, `match`/`exec` arrays and `RegExp.$1`, `split` separator types, `toFixed`/`Math.log(0)`/fractional radix, `arguments` linkage, `anchor()` |
| Pages | `tests/test_jscript_pages.py` | 18 pages under `www_jscript/` compared byte-for-byte against `tests/expected/*.txt`, plus error-page and mixed-language checks |
| VBScript regression | `tests/test_vbscript_regression.py` | the 40-page `www_test` site still renders 40/40 |

Pages are the primary test: `www_jscript/01_basics.asp` … `20_dates_numbers.asp`
each cover one area, and their expected output is checked in. To add one, write
the page, render it, eyeball the output against ECMAScript semantics, save it as
`tests/expected/<page>.txt` and the golden test picks it up automatically.

## How it is built

`ASPPY/jsscript/` is a self-contained engine - no third-party dependencies:

| File | Role |
|---|---|
| `lexer.py`, `parser.py`, `ast.py` | JScript tokenizer, recursive-descent parser and node types |
| `values.py` | value model: primitives, `JSObject`, `JSArray`, `JSFunction`, `JSRegExp`, property descriptors, coercion helpers |
| `interp.py` | tree-walking evaluator: environments, closures, `this`, prototypes, exceptions, statement handlers |
| `runtime.py` | per-request runtime: global object, prototypes, `Enumerator`, `VBArray`, error factories |
| `builtins.py`, `builtins_date.py`, `builtins_json.py` | the standard library |
| `asp_bridge.py` | value conversion both ways, `HostObject` (ASP objects seen from JScript), IIS-style error objects |
| `asp_host.py` | one runtime per request, shared with the VBScript interpreter, unit execution and source-line mapping |

On the ASP side, `ASPPY/asp_page.py` compiles a page into per-language units
(`split_units`, `build_jscript_unit`, `compile_jscript`), `ASPPY/runner_vm.py`
dispatches each node to the right engine, and `ASPPY/asp_cache.py` keys the node
cache by language so the same `.inc` can be used by VBScript and JScript pages.
