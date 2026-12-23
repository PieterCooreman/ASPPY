"""JScript value model: objects, arrays, functions, regexps and conversions.

The model follows ECMAScript 3 (which is what JScript 5.x implements) plus the
subset of ES5 that real-world Classic ASP pages rely on (``JSON``, ``trim``,
``Array.prototype.map`` ...).  Values are represented with plain Python types
where that is lossless, and with wrapper objects where it is not:

===================  ==================================================
ECMAScript           Python
===================  ==================================================
undefined            :data:`UNDEFINED` (singleton)
null                 :data:`NULL` (singleton)
boolean              ``bool``
number               ``int`` / ``float``
string               ``str``
object               :class:`JSObject` or a subclass
function             :class:`JSFunction` / :class:`NativeFunction`
===================  ==================================================

Keeping undefined and null distinct (instead of reusing ``None``) matters:
``typeof null`` must be ``"object"`` while ``typeof undefined`` is
``"undefined"``, and ``null == undefined`` is true but ``null === undefined``
is false.
"""

from __future__ import annotations

import math
import re
from decimal import Decimal


class _Undefined:
    """The single ``undefined`` value."""

    __slots__ = ()
    _instance = None

    def __new__(cls):
        if cls._instance is None:
            cls._instance = super().__new__(cls)
        return cls._instance

    def __repr__(self):
        return "undefined"

    def __bool__(self):
        return False


class _Null:
    """The single ``null`` value."""

    __slots__ = ()
    _instance = None

    def __new__(cls):
        if cls._instance is None:
            cls._instance = super().__new__(cls)
        return cls._instance

    def __repr__(self):
        return "null"

    def __bool__(self):
        return False


UNDEFINED = _Undefined()
NULL = _Null()

#: Property attributes used by :class:`JSObject`.  ``DONT_ENUM`` keeps a
#: property out of ``for...in``; it is used for built-in methods so that
#: ``for (k in obj)`` on a bridged ASP object only yields real data members.
DONT_ENUM = 1
DONT_DELETE = 2
READ_ONLY = 4


class JSObject:
    """An ECMAScript object: an ordered property bag plus a prototype link."""

    __slots__ = ("props", "proto", "class_name", "attrs", "_host")

    def __init__(self, proto=None, class_name="Object"):
        self.props = {}
        self.attrs = {}
        self.proto = proto
        self.class_name = class_name
        #: Optional Python object this JS object mirrors (ASP built-ins).  See
        #: :mod:`ASPPY.jsscript.bridge`.
        self._host = None

    # -- raw property access -------------------------------------------------
    def own(self, key):
        return self.props.get(key, UNDEFINED) if key in self.props else UNDEFINED

    def has_own(self, key):
        return key in self.props

    def get(self, key, rt=None):
        """Read ``key`` following the prototype chain.

        A host object (a bridged Python/ASP object) is consulted first: it may
        expose members that are not in the plain property bag, and it may
        answer dynamically (``Request.QueryString``).
        """
        if key in self.props:
            return self.props[key]
        host = self._host
        if host is not None:
            found, value = host.js_host_get(key, rt)
            if found:
                return value
        if self.proto is not None:
            return self.proto.get(key, rt)
        return UNDEFINED

    def put(self, key, value, rt=None):
        if self._host is not None and self._host.js_host_put(key, value, rt):
            return
        if self.attrs.get(key, 0) & READ_ONLY:
            return
        self.props[key] = value

    def delete(self, key, rt=None):
        if key not in self.props:
            return True
        if self.attrs.get(key, 0) & DONT_DELETE:
            return False
        del self.props[key]
        self.attrs.pop(key, None)
        return True

    def define(self, key, value, attr=0):
        """Define a built-in member (non-enumerable by default in ES5 terms)."""
        self.props[key] = value
        if attr:
            self.attrs[key] = attr
        return value

    def enumerable_keys(self):
        seen = set()
        out = []
        obj = self
        while obj is not None:
            for k in obj.props:
                if k in seen:
                    continue
                seen.add(k)
                if obj.attrs.get(k, 0) & DONT_ENUM:
                    continue
                out.append(k)
            host = obj._host
            if host is not None:
                for k in host.js_host_keys():
                    if k not in seen:
                        seen.add(k)
                        out.append(k)
            obj = obj.proto
        return out

    # -- Python protocol ----------------------------------------------------
    def __repr__(self):
        return "<JSObject %s>" % self.class_name


class JSArray(JSObject):
    """ECMAScript array: dense Python list storage plus ``length``."""

    __slots__ = ("items",)

    def __init__(self, proto=None, items=None):
        super().__init__(proto, "Array")
        self.items = list(items) if items else []

    def get(self, key, rt=None):
        if key == "length":
            return len(self.items)
        idx = array_index(key)
        if idx is not None:
            if 0 <= idx < len(self.items):
                v = self.items[idx]
                return UNDEFINED if v is _HOLE else v
            return UNDEFINED
        return super().get(key, rt)

    def put(self, key, value, rt=None):
        if key == "length":
            n = to_uint32(value)
            if n < len(self.items):
                del self.items[n:]
            else:
                self.items.extend([_HOLE] * (n - len(self.items)))
            return
        idx = array_index(key)
        if idx is not None:
            if idx >= len(self.items):
                self.items.extend([_HOLE] * (idx + 1 - len(self.items)))
            self.items[idx] = value
            return
        super().put(key, value, rt)

    def delete(self, key, rt=None):
        idx = array_index(key)
        if idx is not None:
            if 0 <= idx < len(self.items):
                self.items[idx] = _HOLE
            return True
        return super().delete(key, rt)

    def has_own(self, key):
        if key == "length":
            return True
        idx = array_index(key)
        if idx is not None:
            return 0 <= idx < len(self.items) and self.items[idx] is not _HOLE
        return super().has_own(key)

    def enumerable_keys(self):
        out = [str(i) for i, v in enumerate(self.items) if v is not _HOLE]
        for k in super().enumerable_keys():
            if k not in out and k != "length":
                out.append(k)
        return out

    def to_pylist(self):
        return [UNDEFINED if v is _HOLE else v for v in self.items]


class _Hole:
    __slots__ = ()

    def __repr__(self):
        return "<hole>"


_HOLE = _Hole()


class JSFunction(JSObject):
    """A user-defined ECMAScript function (a closure over ``scope``)."""

    __slots__ = ("params", "body", "scope", "rt", "name", "source",
                 "is_expression", "lexical_this")

    def __init__(self, params, body, scope, rt, name="", source=None,
                 is_expression=False):
        super().__init__(rt.function_prototype if rt else None, "Function")
        self.params = params
        self.body = body
        self.scope = scope
        self.rt = rt
        self.name = name
        self.source = source
        self.is_expression = is_expression
        self.lexical_this = UNDEFINED
        if rt is not None:
            self._install_prototype(rt)

    def _install_prototype(self, rt):
        """Every function gets a fresh prototype object (ES3 13.2)."""
        proto = JSObject(rt.object_prototype, "Object")
        proto.define("constructor", self, DONT_ENUM)
        # Writable (a function's prototype is replaceable), not enumerable.
        self.define("prototype", proto, DONT_ENUM)
        # Function.length: the declared parameter count, read-only, hidden.
        self.define("length", len(self.params), DONT_ENUM | DONT_DELETE)

    def call(self, this_value, args):
        return self.rt.call_user_function(self, this_value, args)

    def construct(self, args):
        proto = self.get("prototype")
        if not isinstance(proto, JSObject):
            proto = self.rt.object_prototype
        obj = JSObject(proto)
        obj.class_name = "Object"
        result = self.call(obj, args)
        if isinstance(result, JSObject):
            return result
        return obj

    def __repr__(self):
        return "<JSFunction %s>" % (self.name or "anonymous")


class NativeFunction(JSObject):
    """A function implemented in Python.

    ``fn`` is called as ``fn(this_value, args)`` where ``args`` is a list.
    ``construct`` optionally overrides ``new f(...)``.
    """

    __slots__ = ("fn", "ctor", "name", "source")

    def __init__(self, fn, rt, name="", length=0, ctor=None, source=None):
        super().__init__(rt.function_prototype if rt else None, "Function")
        self.fn = fn
        self.ctor = ctor
        self.name = name
        self.source = source or "function %s() { [native code] }" % (name or "")
        if length:
            self.define("length", length)

    def call(self, this_value, args):
        return self.fn(this_value, args)

    def construct(self, args):
        if self.ctor is not None:
            return self.ctor(args)
        # A native function used as a constructor: hand it a fresh object.
        obj = JSObject(self.get("prototype") if isinstance(self.get("prototype"), JSObject)
                       else None)
        result = self.fn(obj, args)
        return result if isinstance(result, JSObject) else obj

    def __repr__(self):
        return "<NativeFunction %s>" % (self.name or "anonymous")


class JSRegExp(JSObject):
    """A compiled regular expression with JScript's ``exec``/``test`` state."""

    __slots__ = ("pattern", "flags", "last_index", "_rx", "_global", "rt")

    def __init__(self, pattern, flags, rt):
        super().__init__(rt.regexp_prototype if rt else None, "RegExp")
        self.rt = rt
        self.pattern = pattern
        self.flags = flags
        self.last_index = 0
        self._global = "g" in flags
        pyflags = 0
        if "i" in flags:
            pyflags |= re.IGNORECASE
        if "m" in flags:
            pyflags |= re.MULTILINE
        try:
            self._rx = re.compile(translate_regexp(pattern), pyflags)
        except re.error as exc:
            raise JSError(rt.syntax_error("Invalid regular expression: %s" % exc)) from None

    def get(self, key, rt=None):
        if key == "source":
            return self.pattern
        if key == "global":
            return "g" in self.flags
        if key == "ignoreCase":
            return "i" in self.flags
        if key == "multiline":
            return "m" in self.flags
        if key == "lastIndex":
            return self.last_index
        return super().get(key, rt)

    def put(self, key, value, rt=None):
        if key == "lastIndex":
            self.last_index = to_uint32(value)
            return
        super().put(key, value, rt)

    def exec(self, string):
        """Return a match array (with ``index``/``input``) or ``null``."""
        if self._global:
            start = self.last_index
            if start > len(string):
                self.last_index = 0
                return NULL
        else:
            start = 0
        m = self._rx.search(string, start)
        if m is None:
            if self._global:
                self.last_index = 0
            return NULL
        if self._global:
            self.last_index = m.end() if m.end() > m.start() else m.end() + 1
        # JScript, unlike ECMAScript, fills a capture group that did not
        # participate in the match with "" rather than undefined. Legacy ASP
        # code leans on that: `Mo.U()` in the MAE framework calls
        # `fromURIString(match[3])`, and a query-less URL leaves group 3
        # unmatched, so ES semantics would blow up on `undefined.split("&")`.
        #
        # The result is a real Array (so `join`, `slice`, ... work): JScript
        # returns an Array with extra index/input members, not a plain object.
        proto = self.rt.array_prototype if self.rt is not None else None
        arr = JSArray(proto, [g if g is not None else "" for g in m.groups()])
        arr.items.insert(0, m.group(0))
        arr.define("index", m.start())
        arr.define("input", string)
        return arr

    def test(self, string):
        return self.exec(string) is not NULL

    def __repr__(self):
        return "/%s/%s" % (self.pattern, self.flags)


class ArgumentsArray(JSArray):
    """``arguments`` with JScript's parameter linkage.

    ``arguments[i]`` and the i-th named parameter are the same slot: writing
    either one is visible through the other (ES3 10.1.8).  The engine keeps
    parameters in the call frame's ``vars`` dict, so the array delegates the
    mapped indices there.
    """

    __slots__ = ("_vars", "_params")

    def __init__(self, proto, args, vars_map, params):
        super().__init__(proto, args)
        self._vars = vars_map
        self._params = tuple(params or ())

    def _mapped(self, key):
        idx = array_index(key)
        if idx is not None and idx < len(self._params):
            return self._params[idx]
        return None

    def get(self, key, rt=None):
        name = self._mapped(key)
        if name is not None:
            return self._vars.get(name, UNDEFINED)
        return super().get(key, rt)

    def put(self, key, value, rt=None):
        name = self._mapped(key)
        if name is not None:
            self._vars[name] = value
        super().put(key, value, rt)


class JSDateVariant(JSObject):
    """A COM date as JScript sees it: ``typeof`` is ``"date"``.

    IIS hands an ADO date field over as a VARIANT of type VT_DATE; JScript
    reports ``typeof`` ``"date"`` for it, prints it as a date string and lets
    ``new Date(value)`` copy it.
    """

    __slots__ = ("ms",)
    js_typeof_name = "date"

    def __init__(self, ms, rt):
        super().__init__(rt.date_prototype if rt is not None else None, "Date")
        self.ms = ms

    def __repr__(self):
        return "<JSDateVariant %r>" % self.ms


class JSError(Exception):
    """A thrown ECMAScript value travelling through the Python stack.

    ``value`` is the thrown JS value (anything: Error object, string, number).
    """

    def __init__(self, value, js_line=None, js_col=None, js_file=None):
        super().__init__(repr(value))
        self.value = value
        self.js_line = js_line
        self.js_col = js_col
        self.js_file = js_file


class JSParseError(Exception):
    """A compile-time syntax error in JScript source."""


# ---------------------------------------------------------------------------
# Numeric helpers
# ---------------------------------------------------------------------------

def array_index(key):
    """Return ``key`` as an array index (0 <= n < 2^32-1) or None."""
    if type(key) is not str or not key or not key.isdigit():
        return None
    n = int(key)
    if n >= 4294967295:
        return None
    # "01" is a plain property, "1" is an index.
    return n if str(n) == key else None


MAX_SAFE = 2 ** 53


def to_int32(value):
    n = to_number(value)
    if math.isnan(n) or math.isinf(n):
        return 0
    n = int(n) % 4294967296
    return n - 4294967296 if n >= 2147483648 else n


def to_uint32(value):
    n = to_number(value)
    if math.isnan(n) or math.isinf(n):
        return 0
    return int(n) % 4294967296


def to_integer(value):
    n = to_number(value)
    if math.isnan(n):
        return 0
    if math.isinf(n):
        return n
    return int(math.floor(abs(n))) * (1 if n >= 0 else -1)


def to_number(value):
    """ECMAScript ``ToNumber``."""
    if value is UNDEFINED:
        return float("nan")
    if value is NULL or value is False:
        return 0
    if value is True:
        return 1
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return value
    if isinstance(value, str):
        return string_to_number(value)
    if isinstance(value, JSObject):
        return to_number(to_primitive(value, "number"))
    return float("nan")


_NUM_RE = re.compile(r"^[+-]?(?:0[xX][0-9a-fA-F]+|(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)$")
_INF_RE = re.compile(r"^[+-]?(?:Infinity|infinity)$")


def string_to_number(text):
    s = text.strip()
    if not s:
        return 0
    if _INF_RE.match(s):
        return float("-inf") if s.startswith("-") else float("inf")
    if _NUM_RE.match(s):
        sign = 1
        body = s
        if body[0] in "+-":
            sign = -1 if body[0] == "-" else 1
            body = body[1:]
        if body[:2].lower() == "0x":
            return sign * int(body[2:], 16)
        if "." in body or "e" in body or "E" in body:
            return sign * float(body)
        return sign * int(body)
    return float("nan")


def to_boolean(value):
    """ECMAScript ``ToBoolean``."""
    if value is UNDEFINED or value is NULL:
        return False
    if value is True or value is False:
        return value
    if isinstance(value, (int, float)):
        return not (value == 0 or (isinstance(value, float) and math.isnan(value)))
    if isinstance(value, str):
        return len(value) > 0
    return True


def string_to_js(text):
    """Normalise a Python string into a JS string value."""
    return text if isinstance(text, str) else str(text)


def js_to_string(value):
    """ECMAScript ``ToString``."""
    if value is UNDEFINED:
        return "undefined"
    if value is NULL:
        return "null"
    if value is True:
        return "true"
    if value is False:
        return "false"
    if isinstance(value, str):
        return value
    if isinstance(value, int):
        return number_to_string(value)
    if isinstance(value, float):
        return number_to_string(value)
    if isinstance(value, JSObject):
        return to_string(to_primitive(value, "string"))
    return str(value)


def to_string(value):
    """``ToString`` shortcut that tolerates any input."""
    return js_to_string(value)


def to_primitive(value, hint="default"):
    """ECMAScript ``ToPrimitive`` using valueOf/toString at most twice."""
    if not isinstance(value, JSObject):
        return value
    order = ("toString", "valueOf") if hint == "string" else ("valueOf", "toString")
    for name in order:
        fn = value.get(name)
        if isinstance(fn, (JSFunction, NativeFunction)):
            result = fn.call(value, [])
            if not isinstance(result, JSObject):
                return result
    return js_to_string(value)


def to_object(value, rt):
    """ECMAScript ``ToObject``: boxes primitives, returns objects as-is."""
    if isinstance(value, JSObject):
        return value
    if value is UNDEFINED or value is NULL:
        raise JSError(rt.type_error("'null' or 'undefined' has no properties"))
    if isinstance(value, str):
        obj = JSObject(rt.string_prototype, "String")
        obj.define("[[PrimitiveValue]]", value)
        obj.props["0"] = value  # not the real semantics, see get_length below
        return JSStringObject(value, rt)
    if isinstance(value, bool):
        return JSBooleanObject(value, rt)
    return JSNumberObject(to_number(value), rt)


class JSStringObject(JSObject):
    __slots__ = ("value",)

    def __init__(self, value, rt):
        super().__init__(rt.string_prototype, "String")
        self.value = value

    def get(self, key, rt_=None):
        if key == "length":
            return len(self.value)
        idx = array_index(key)
        if idx is not None:
            if idx < len(self.value):
                return self.value[idx]
            return UNDEFINED
        return super().get(key, rt_)

    def has_own(self, key):
        idx = array_index(key)
        if idx is not None:
            return idx < len(self.value)
        return key == "length" or super().has_own(key)


class JSNumberObject(JSObject):
    __slots__ = ("value",)

    def __init__(self, value, rt):
        super().__init__(rt.number_prototype, "Number")
        self.value = value


class JSBooleanObject(JSObject):
    __slots__ = ("value",)

    def __init__(self, value, rt):
        super().__init__(rt.boolean_prototype, "Boolean")
        self.value = value


def number_to_string(x):
    """Format a number exactly the way JScript's ``String(n)`` does."""
    if isinstance(x, bool):
        return "true" if x else "false"
    if isinstance(x, int):
        if abs(x) < 10 ** 21:
            return str(x)
        x = float(x)
    if isinstance(x, float):
        if math.isnan(x):
            return "NaN"
        if math.isinf(x):
            return "Infinity" if x > 0 else "-Infinity"
        if x == 0:
            return "0"
        if x.is_integer() and abs(x) < 10 ** 21:
            return str(int(x))
        ax = abs(x)
        sign = "-" if x < 0 else ""
        digits, exp10 = _shortest_digits(ax)
        # ECMAScript: decimal notation for 1e-6 <= |x| < 1e21, else exponent.
        if 1e-6 <= ax < 1e21:
            if exp10 >= 0:
                if exp10 + 1 >= len(digits):
                    return sign + digits + "0" * (exp10 + 1 - len(digits))
                return sign + digits[:exp10 + 1] + "." + digits[exp10 + 1:]
            return sign + "0." + "0" * (-exp10 - 1) + digits
        e = exp10
        mant = digits[0] + ("." + digits[1:] if len(digits) > 1 else "")
        return sign + mant + "e" + ("+" if e >= 0 else "-") + str(abs(e))
    return str(x)


def _shortest_digits(x):
    """Return (digit string, decimal exponent) for the shortest round-trip form."""
    d = Decimal(repr(float(x)))
    sign, digits, exp = d.as_tuple()
    ds = "".join(str(c) for c in digits).lstrip("0")
    if not ds:
        return "0", 0
    # exp is the exponent applied to the last digit
    e = exp + len(digits) - 1
    ds = ds.rstrip("0") or "0"
    return ds, e


def number_from_string_strict(text):
    """Parse a number for ``Number(str)`` (no partial parses)."""
    return string_to_number(text)


# ---------------------------------------------------------------------------
# Regular expressions
# ---------------------------------------------------------------------------

_JS_CLASS_MAP = {
    # JScript allows a few escapes inside character classes that Python's re
    # treats as literal backslashes.
    r"\-": r"\-",
}


def translate_regexp(pattern):
    """Translate a JScript regexp source into a Python ``re`` pattern.

    Differences handled: ``$`` anchors before a trailing newline (Python's
    ``$`` already matches there), and the ``\\cX`` control-escape form.
    """
    out = []
    i = 0
    n = len(pattern)
    in_class = False
    while i < n:
        ch = pattern[i]
        if ch == "\\" and i + 1 < n:
            nxt = pattern[i + 1]
            if nxt == "c" and i + 2 < n:
                ctrl = chr(ord(pattern[i + 2].upper()) - 64)
                out.append(re.escape(ctrl))
                i += 3
                continue
            if nxt == "x" and i + 3 < n:
                try:
                    out.append(re.escape(chr(int(pattern[i + 2:i + 4], 16))))
                    i += 4
                    continue
                except ValueError:
                    pass
            if nxt == "u" and i + 5 < n:
                try:
                    out.append(re.escape(chr(int(pattern[i + 2:i + 6], 16))))
                    i += 6
                    continue
                except ValueError:
                    pass
            out.append(ch)
            out.append(nxt)
            i += 2
            continue
        if ch == "[":
            in_class = True
        elif ch == "]":
            in_class = False
        elif ch == "/" and not in_class:
            out.append("\\/")
            i += 1
            continue
        out.append(ch)
        i += 1
    return "".join(out)


def regexp_last_match(rt):
    """JScript's ``RegExp.$1``.. ``$9`` / ``lastMatch`` statics."""
    return rt.regexp_statics
