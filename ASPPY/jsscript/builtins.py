"""JScript built-in objects and global functions.

Covers the ECMAScript 3 library that JScript 5.x implements, the ES5 additions
that Classic ASP code in the wild actually uses (``trim``, ``JSON``, array
iteration helpers, ``Function.prototype.bind``), and the Microsoft-only extras
(``ScriptEngine``, ``ActiveXObject``, ``Enumerator``, ``escape``/``unescape``).
"""

from __future__ import annotations

import math
import random
import time
import urllib.parse
from decimal import Decimal, ROUND_HALF_UP

from ..vb_runtime import VBScriptRuntimeError

from .values import (
    DONT_ENUM, JSError, JSArray, JSBooleanObject, JSFunction, JSNumberObject,
    JSObject, JSRegExp, JSStringObject, NativeFunction, NULL, UNDEFINED,
    js_to_string, number_to_string, string_to_number, to_boolean, to_int32,
    to_integer, to_number, to_object, to_primitive, to_string, to_uint32,
)


def _arg(args, i, default=UNDEFINED):
    return args[i] if i < len(args) else default


def define_method(obj, name, fn, rt, length=0):
    value = NativeFunction(fn, rt, name, length)
    obj.define(name, value, DONT_ENUM)
    return value


def install(rt):
    _install_object(rt)
    _install_function(rt)
    _install_array(rt)
    _install_string(rt)
    _install_number(rt)
    _install_regexp(rt)
    _install_errors(rt)
    _install_math(rt)
    _install_globals(rt)
    from .builtins_date import install_date
    install_date(rt)
    from .builtins_json import install_json
    install_json(rt)


# ---------------------------------------------------------------------------
# Object
# ---------------------------------------------------------------------------

def _install_object(rt):
    proto = rt.object_prototype

    def _tostring(this, args):
        cls = "Object"
        if isinstance(this, JSArray):
            cls = "Array"
        elif isinstance(this, JSRegExp):
            cls = "RegExp"
        elif isinstance(this, JSStringObject) or isinstance(this, str):
            cls = "String"
        elif isinstance(this, JSNumberObject) or (isinstance(this, (int, float)) and not isinstance(this, bool)):
            cls = "Number"
        elif isinstance(this, JSBooleanObject) or isinstance(this, bool):
            cls = "Boolean"
        elif isinstance(this, (JSFunction, NativeFunction)):
            cls = "Function"
        elif isinstance(this, JSObject):
            cls = this.class_name or "Object"
        elif this is UNDEFINED:
            return "[object Undefined]"
        elif this is NULL:
            return "[object Null]"
        return "[object %s]" % cls

    define_method(proto, "toString", _tostring, rt)

    def _to_locale_string(this, args):
        return _tostring(this, args)

    define_method(proto, "toLocaleString", _to_locale_string, rt)

    def _value_of(this, args):
        return this

    define_method(proto, "valueOf", _value_of, rt)

    def _has_own(this, args):
        key = js_to_string(_arg(args, 0))
        if isinstance(this, JSObject):
            if this.has_own(key):
                return True
            host = this._host
            if host is not None:
                return host.js_host_has(key)
            return False
        if isinstance(this, str):
            return key == "length" or (key.isdigit() and int(key) < len(this))
        return False

    define_method(proto, "hasOwnProperty", _has_own, rt, 1)

    def _is_proto_of(this, args):
        target = _arg(args, 0)
        if not isinstance(this, JSObject) or not isinstance(target, JSObject):
            return False
        cur = target.proto
        while cur is not None:
            if cur is this:
                return True
            cur = cur.proto
        return False

    define_method(proto, "isPrototypeOf", _is_proto_of, rt, 1)

    def _property_is_enumerable(this, args):
        key = js_to_string(_arg(args, 0))
        if isinstance(this, JSObject):
            return this.has_own(key) and not (this.attrs.get(key, 0) & DONT_ENUM)
        return False

    define_method(proto, "propertyIsEnumerable", _property_is_enumerable, rt, 1)

    def Object_ctor(this, args):
        value = _arg(args, 0)
        if value is UNDEFINED or value is NULL:
            return JSObject(rt.object_prototype)
        return to_object(value, rt)

    ctor = NativeFunction(Object_ctor, rt, "Object", 1, ctor=lambda args: Object_ctor(None, args))
    ctor.define("prototype", rt.object_prototype, DONT_ENUM)
    ctor.define("length", 1, DONT_ENUM)
    rt.object_prototype.define("constructor", ctor, DONT_ENUM)

    def _keys(this, args):
        obj = to_object(_arg(args, 0), rt)
        arr = JSArray(rt.array_prototype)
        for k in obj.enumerable_keys():
            arr.items.append(k)
        return arr

    ctor.define("keys", NativeFunction(_keys, rt, "keys", 1), DONT_ENUM)

    def _create(this, args):
        proto = _arg(args, 0)
        obj = JSObject(proto if isinstance(proto, JSObject) else None if proto is NULL else rt.object_prototype)
        return obj

    ctor.define("create", NativeFunction(_create, rt, "create", 1), DONT_ENUM)
    rt.set_global("Object", ctor)
    rt.object_constructor = ctor


# ---------------------------------------------------------------------------
# Function
# ---------------------------------------------------------------------------

def _install_function(rt):
    proto = rt.function_prototype

    def _call(this, args):
        if not isinstance(this, (JSFunction, NativeFunction)):
            raise JSError(rt.type_error("Function.prototype.call: not a function"))
        this_arg = _arg(args, 0)
        return this.call(this_arg, list(args[1:]))

    define_method(proto, "call", _call, rt, 1)

    def _apply(this, args):
        if not isinstance(this, (JSFunction, NativeFunction)):
            raise JSError(rt.type_error("Function.prototype.apply: not a function"))
        this_arg = _arg(args, 0)
        array_arg = _arg(args, 1)
        if array_arg is UNDEFINED or array_arg is NULL:
            call_args = []
        elif isinstance(array_arg, JSArray):
            call_args = array_arg.to_pylist()
        elif isinstance(array_arg, JSObject):
            length = to_uint32(array_arg.get("length", rt))
            call_args = [array_arg.get(str(i), rt) for i in range(length)]
        else:
            raise JSError(rt.type_error("Function.prototype.apply: arguments must be an array"))
        return this.call(this_arg, call_args)

    define_method(proto, "apply", _apply, rt, 2)

    def _bind(this, args):
        target = this
        if not isinstance(target, (JSFunction, NativeFunction)):
            raise JSError(rt.type_error("Function.prototype.bind: not a function"))
        bound_this = _arg(args, 0)
        bound_args = list(args[1:])

        def _bound(this_value, call_args):
            return target.call(bound_this, bound_args + list(call_args))

        fn = NativeFunction(_bound, rt, "bound " + getattr(target, "name", ""))
        fn.define("length", max(0, _function_length(target) - len(bound_args)), DONT_ENUM)
        return fn

    define_method(proto, "bind", _bind, rt, 1)

    def _to_string(this, args):
        if isinstance(this, NativeFunction):
            return this.source
        if isinstance(this, JSFunction):
            if this.source:
                return this.source
            return "function %s() {\n    [code]\n}" % (this.name or "anonymous")
        raise JSError(rt.type_error("Function.prototype.toString: not a function"))

    define_method(proto, "toString", _to_string, rt)

    def Function_ctor(this, args):
        params = ",".join(js_to_string(a) for a in args[:-1]) if len(args) > 1 else ""
        body = js_to_string(args[-1]) if args else ""
        source = "function anonymous(%s) {\n%s\n}" % (params, body)
        from .parser import parse
        from . import ast
        try:
            program = parse("(" + source + ")", "Function",
                            asp_mode=getattr(rt, "asp_mode", False))
        except Exception as exc:
            raise JSError(rt.syntax_error(str(exc))) from None
        expr = program.body[0].expr
        return rt.interp.eval(expr, rt.global_env)

    ctor = NativeFunction(Function_ctor, rt, "Function", 1,
                          ctor=lambda args: Function_ctor(None, args))
    ctor.define("prototype", proto, DONT_ENUM)
    proto.define("constructor", ctor, DONT_ENUM)
    rt.set_global("Function", ctor)
    rt.function_constructor = ctor


def _function_length(fn):
    if isinstance(fn, JSFunction):
        return len(fn.params)
    length = fn.get("length")
    return length if isinstance(length, int) else 0


# ---------------------------------------------------------------------------
# Array
# ---------------------------------------------------------------------------

def _as_array(this, rt, method):
    if isinstance(this, JSArray):
        return this
    if isinstance(this, JSObject):
        length = to_uint32(this.get("length", rt))
        arr = JSArray(rt.array_prototype)
        arr.items = [this.get(str(i), rt) for i in range(length)]
        return arr
    raise JSError(rt.type_error("Array.prototype.%s called on a non-array" % method))


def _install_array(rt):
    proto = rt.array_prototype

    def _to_string(this, args):
        return _join_impl(this, [","], rt)

    define_method(proto, "toString", _to_string, rt)

    def _to_locale_string(this, args):
        return _join_impl(this, [","], rt)

    define_method(proto, "toLocaleString", _to_locale_string, rt)

    define_method(proto, "join", lambda this, args: _join_impl(this, args, rt), rt, 1)
    define_method(proto, "push", lambda this, args: _push(this, args, rt), rt, 1)
    define_method(proto, "pop", lambda this, args: _pop(this, rt), rt)
    define_method(proto, "shift", lambda this, args: _shift(this, rt), rt)
    define_method(proto, "unshift", lambda this, args: _unshift(this, args, rt), rt, 1)
    define_method(proto, "reverse", lambda this, args: _reverse(this, rt), rt)
    define_method(proto, "slice", lambda this, args: _slice(this, args, rt), rt, 2)
    define_method(proto, "splice", lambda this, args: _splice(this, args, rt), rt, 2)
    define_method(proto, "concat", lambda this, args: _concat(this, args, rt), rt, 1)
    define_method(proto, "sort", lambda this, args: _sort(this, args, rt), rt, 1)
    define_method(proto, "indexOf", lambda this, args: _index_of(this, args, rt), rt, 1)
    define_method(proto, "lastIndexOf", lambda this, args: _last_index_of(this, args, rt), rt, 1)
    define_method(proto, "forEach", lambda this, args: _iterate(this, args, rt, "forEach"), rt, 1)
    define_method(proto, "map", lambda this, args: _iterate(this, args, rt, "map"), rt, 1)
    define_method(proto, "filter", lambda this, args: _iterate(this, args, rt, "filter"), rt, 1)
    define_method(proto, "some", lambda this, args: _iterate(this, args, rt, "some"), rt, 1)
    define_method(proto, "every", lambda this, args: _iterate(this, args, rt, "every"), rt, 1)
    define_method(proto, "reduce", lambda this, args: _reduce(this, args, rt, False), rt, 1)
    define_method(proto, "reduceRight", lambda this, args: _reduce(this, args, rt, True), rt, 1)

    def Array_ctor(this, args):
        arr = JSArray(proto)
        if len(args) == 1 and isinstance(args[0], (int, float)) and not isinstance(args[0], bool):
            n = to_uint32(args[0])
            if n != args[0]:
                raise JSError(rt.range_error("Array length must be a finite positive integer"))
            arr.items = [UNDEFINED] * n
        else:
            arr.items = list(args)
        return arr

    ctor = NativeFunction(Array_ctor, rt, "Array", 1, ctor=lambda args: Array_ctor(None, args))
    ctor.define("prototype", proto, DONT_ENUM)
    proto.define("constructor", ctor, DONT_ENUM)

    def _is_array(this, args):
        return isinstance(_arg(args, 0), JSArray)

    ctor.define("isArray", NativeFunction(_is_array, rt, "isArray", 1), DONT_ENUM)
    rt.set_global("Array", ctor)
    rt.array_constructor = ctor


def _join_impl(this, args, rt):
    sep = "," if _arg(args, 0) is UNDEFINED else js_to_string(_arg(args, 0))
    arr = _as_array(this, rt, "join")
    parts = []
    for item in arr.items:
        if item is UNDEFINED or item is NULL:
            parts.append("")
        else:
            parts.append(js_to_string(item))
    return sep.join(parts)


def _push(this, args, rt):
    arr = _as_array(this, rt, "push")
    arr.items.extend(args)
    return len(arr.items)


def _pop(this, rt):
    arr = _as_array(this, rt, "pop")
    if not arr.items:
        return UNDEFINED
    return arr.items.pop()


def _shift(this, rt):
    arr = _as_array(this, rt, "shift")
    if not arr.items:
        return UNDEFINED
    return arr.items.pop(0)


def _unshift(this, args, rt):
    arr = _as_array(this, rt, "unshift")
    for i, value in enumerate(args):
        arr.items.insert(i, value)
    return len(arr.items)


def _reverse(this, rt):
    arr = _as_array(this, rt, "reverse")
    arr.items.reverse()
    return arr


def _slice(this, args, rt):
    arr = _as_array(this, rt, "slice")
    length = len(arr.items)
    start = _relative_index(_arg(args, 0), length, 0)
    end = _relative_index(_arg(args, 1), length, length)
    out = JSArray(rt.array_prototype, arr.items[start:end])
    return out


def _relative_index(value, length, default):
    if value is UNDEFINED:
        return default
    n = to_integer(value)
    if n < 0:
        return max(length + n, 0)
    return min(n, length)


def _splice(this, args, rt):
    arr = _as_array(this, rt, "splice")
    length = len(arr.items)
    start = _relative_index(_arg(args, 0), length, 0)
    if len(args) < 2:
        delete_count = length - start
    else:
        delete_count = max(0, min(to_integer(args[1]), length - start))
    removed = arr.items[start:start + delete_count]
    insert = list(args[2:])
    arr.items[start:start + delete_count] = insert
    return JSArray(rt.array_prototype, removed)


def _concat(this, args, rt):
    out = JSArray(rt.array_prototype)
    if isinstance(this, JSArray):
        out.items.extend(this.items)
    else:
        out.items.append(this)
    for value in args:
        if isinstance(value, JSArray):
            out.items.extend(value.items)
        else:
            out.items.append(value)
    return out


def _sort(this, args, rt):
    arr = _as_array(this, rt, "sort")
    compare = _arg(args, 0)
    items = [v for v in arr.items]

    if isinstance(compare, (JSFunction, NativeFunction)):
        import functools

        def cmp(a, b):
            if a is UNDEFINED:
                return 0 if b is UNDEFINED else 1
            if b is UNDEFINED:
                return -1
            result = to_number(compare.call(UNDEFINED, [a, b]))
            if isinstance(result, float) and math.isnan(result):
                return 0
            return -1 if result < 0 else (1 if result > 0 else 0)

        items.sort(key=functools.cmp_to_key(cmp))
    else:
        defined = [v for v in items if v is not UNDEFINED]
        undefined_count = len(items) - len(defined)
        defined.sort(key=lambda v: js_to_string(v))
        items = defined + [UNDEFINED] * undefined_count
    arr.items = items
    return arr


def _index_of(this, args, rt):
    arr = _as_array(this, rt, "indexOf")
    target = _arg(args, 0)
    start = 0
    if len(args) > 1:
        start = to_integer(args[1])
        if start < 0:
            start = max(0, len(arr.items) + start)
    for i in range(start, len(arr.items)):
        if arr.items[i] is not UNDEFINED and rt.interp.strict_equals(arr.items[i], target):
            return i
    return -1


def _last_index_of(this, args, rt):
    arr = _as_array(this, rt, "lastIndexOf")
    target = _arg(args, 0)
    start = len(arr.items) - 1
    if len(args) > 1:
        start = to_integer(args[1])
        if start < 0:
            start = len(arr.items) + start
        start = min(start, len(arr.items) - 1)
    i = start
    while i >= 0:
        if arr.items[i] is not UNDEFINED and rt.interp.strict_equals(arr.items[i], target):
            return i
        i -= 1
    return -1


def _iterate(this, args, rt, mode):
    arr = _as_array(this, rt, mode)
    fn = _arg(args, 0)
    this_arg = _arg(args, 1)
    if not isinstance(fn, (JSFunction, NativeFunction)):
        raise JSError(rt.type_error("Array.prototype.%s: callback is not a function" % mode))
    result = JSArray(rt.array_prototype)
    for i, value in enumerate(list(arr.items)):
        if value is UNDEFINED:
            continue
        outcome = fn.call(this_arg, [value, i, arr])
        if mode == "forEach":
            continue
        if mode == "map":
            result.items.append(outcome)
        elif mode == "filter":
            if to_boolean(outcome):
                result.items.append(value)
        elif mode == "some":
            if to_boolean(outcome):
                return True
        elif mode == "every":
            if not to_boolean(outcome):
                return False
    if mode == "some":
        return False
    if mode == "every":
        return True
    if mode == "forEach":
        return UNDEFINED
    return result


def _reduce(this, args, rt, from_right):
    arr = _as_array(this, rt, "reduce")
    fn = _arg(args, 0)
    if not isinstance(fn, (JSFunction, NativeFunction)):
        raise JSError(rt.type_error("Array.prototype.reduce: callback is not a function"))
    values = [v for v in arr.items if v is not UNDEFINED]
    if len(args) > 1:
        acc = args[1]
    else:
        if not values:
            raise JSError(rt.type_error("Array.prototype.reduce: empty array"))
        acc = values.pop(0 if not from_right else -1)
    if from_right:
        values.reverse()
    for value in values:
        acc = fn.call(UNDEFINED, [acc, value])
    return acc


# ---------------------------------------------------------------------------
# String
# ---------------------------------------------------------------------------

def _this_str_factory(rt):
    class _Err(Exception):
        pass

    def conv(this):
        if isinstance(this, JSStringObject):
            return this.value
        if this is UNDEFINED or this is NULL:
            raise JSError(rt.type_error("String.prototype method called on null or undefined"))
        return js_to_string(this)

    return conv


def _install_string(rt):
    proto = rt.string_prototype
    conv = _this_str_factory(rt)

    def _char_at(this, args):
        s = conv(this)
        i = to_integer(_arg(args, 0, 0))
        if 0 <= i < len(s):
            return s[i]
        return ""

    def _char_code_at(this, args):
        s = conv(this)
        i = to_integer(_arg(args, 0, 0))
        if 0 <= i < len(s):
            return ord(s[i])
        return float("nan")

    def _index_of(this, args):
        s = conv(this)
        needle = js_to_string(_arg(args, 0))
        pos = to_integer(_arg(args, 1, 0))
        return s.find(needle, max(0, pos))

    def _last_index_of(this, args):
        s = conv(this)
        needle = js_to_string(_arg(args, 0))
        if len(args) > 1 and args[1] is not UNDEFINED:
            pos = to_integer(args[1])
            if isinstance(args[1], float) and math.isnan(args[1]):
                pos = len(s)
            pos = min(max(pos, 0), len(s))
            return s.rfind(needle, 0, pos + len(needle))
        return s.rfind(needle)

    def _concat(this, args):
        return conv(this) + "".join(js_to_string(a) for a in args)

    def _slice(this, args):
        s = conv(this)
        length = len(s)
        start = _relative_index(_arg(args, 0), length, 0)
        end = _relative_index(_arg(args, 1), length, length)
        return s[start:end] if end > start else ""

    def _substring(this, args):
        s = conv(this)
        length = len(s)
        start = _clamp_index(_arg(args, 0), length, 0)
        end = _clamp_index(_arg(args, 1), length, length)
        if start > end:
            start, end = end, start
        return s[start:end]

    def _substr(this, args):
        s = conv(this)
        length = len(s)
        start = to_integer(_arg(args, 0, 0))
        if start < 0:
            start = max(length + start, 0)
        count = length - start if len(args) < 2 or args[1] is UNDEFINED else to_integer(args[1])
        count = max(0, min(count, length - start))
        return s[start:start + count]

    def _split(this, args):
        s = conv(this)
        sep = _arg(args, 0)
        limit = 4294967295
        if len(args) > 1 and args[1] is not UNDEFINED:
            limit = to_uint32(args[1])
        if limit == 0:
            return JSArray(rt.array_prototype)
        if sep is UNDEFINED:
            return JSArray(rt.array_prototype, [s])
        if isinstance(sep, JSRegExp):
            return _split_regexp(s, sep, limit, rt)
        sep_str = js_to_string(sep)
        if sep_str == "":
            return JSArray(rt.array_prototype, list(s)[:limit])
        parts = s.split(sep_str)
        return JSArray(rt.array_prototype, parts[:limit])

    def _match(this, args):
        s = conv(this)
        rx = _arg(args, 0)
        if not isinstance(rx, JSRegExp):
            rx = rt.make_regexp(rx if rx is not UNDEFINED else "", "")
        if "g" not in rx.flags:
            result = rx.exec(s)
            # match() sets RegExp.$1..$9 exactly like exec() does.
            _update_statics(rt, rx, result, s)
            return result
        results = JSArray(rt.array_prototype)
        pos = 0
        while pos <= len(s):
            m = rx._rx.search(s, pos)
            if m is None:
                break
            results.items.append(m.group(0))
            pos = m.end() if m.end() > m.start() else m.end() + 1
        if not results.items:
            rt.regexp_statics["$1"] = ""
            return NULL
        return results

    def _search(this, args):
        s = conv(this)
        rx = _arg(args, 0)
        if not isinstance(rx, JSRegExp):
            rx = rt.make_regexp(rx if rx is not UNDEFINED else "", "")
        m = rx._rx.search(s)
        return -1 if m is None else m.start()

    def _replace(this, args):
        s = conv(this)
        search = _arg(args, 0)
        replacement = _arg(args, 1)
        if isinstance(search, JSRegExp):
            return _replace_regexp(s, search, replacement, rt)
        target = js_to_string(search)
        if isinstance(replacement, (JSFunction, NativeFunction)):
            idx = s.find(target)
            if idx < 0:
                return s
            value = js_to_string(replacement.call(UNDEFINED, [target, idx, s]))
            return s[:idx] + value + s[idx + len(target):]
        return s.replace(target, _expand_replacement(js_to_string(replacement), None, s), 1)

    def _to_lower(this, args):
        return conv(this).lower()

    def _to_upper(this, args):
        return conv(this).upper()

    def _locale_compare(this, args):
        s = conv(this)
        other = js_to_string(_arg(args, 0))
        if s < other:
            return -1
        return 1 if s > other else 0

    def _trim(this, args):
        return conv(this).strip()

    def _value_of(this, args):
        return conv(this)

    def _to_string(this, args):
        return conv(this)

    define_method(proto, "charAt", _char_at, rt, 1)
    define_method(proto, "charCodeAt", _char_code_at, rt, 1)
    define_method(proto, "indexOf", _index_of, rt, 1)
    define_method(proto, "lastIndexOf", _last_index_of, rt, 1)
    define_method(proto, "concat", _concat, rt, 1)
    define_method(proto, "slice", _slice, rt, 2)
    define_method(proto, "substring", _substring, rt, 2)
    define_method(proto, "substr", _substr, rt, 2)
    define_method(proto, "split", _split, rt, 2)
    define_method(proto, "match", _match, rt, 1)
    define_method(proto, "search", _search, rt, 1)
    define_method(proto, "replace", _replace, rt, 2)
    define_method(proto, "toLowerCase", _to_lower, rt)
    define_method(proto, "toUpperCase", _to_upper, rt)
    define_method(proto, "toLocaleLowerCase", _to_lower, rt)
    define_method(proto, "toLocaleUpperCase", _to_upper, rt)
    define_method(proto, "localeCompare", _locale_compare, rt, 1)
    define_method(proto, "trim", _trim, rt)
    define_method(proto, "valueOf", _value_of, rt)
    define_method(proto, "toString", _to_string, rt)

    # Legacy HTML wrapper methods still present in JScript.
    def _html(tag_open, tag_close):
        def wrapper(this, args):
            return tag_open + conv(this) + tag_close
        return wrapper

    for name, open_tag, close_tag in (
        ("big", "<big>", "</big>"),
        ("blink", "<blink>", "</blink>"), ("bold", "<b>", "</b>"),
        ("fixed", "<tt>", "</tt>"), ("italics", "<i>", "</i>"),
        ("small", "<small>", "</small>"), ("strike", "<strike>", "</strike>"),
        ("sub", "<sub>", "</sub>"), ("sup", "<sup>", "</sup>"),
    ):
        define_method(proto, name, _html(open_tag, close_tag), rt)

    def _anchor(this, args):
        # `"x".anchor("n")` is <a name="n">x</a>: the argument is the name, not
        # the text (JScript 5.8 keeps the pre-HTML-4 signature).
        return '<a name="%s">%s</a>' % (js_to_string(_arg(args, 0)), conv(this))

    def _fontcolor(this, args):
        return '<font color="%s">%s</font>' % (js_to_string(_arg(args, 0)), conv(this))

    def _fontsize(this, args):
        return '<font size="%s">%s</font>' % (js_to_string(_arg(args, 0)), conv(this))

    def _link(this, args):
        return '<a href="%s">%s</a>' % (js_to_string(_arg(args, 0)), conv(this))

    define_method(proto, "anchor", _anchor, rt, 1)
    define_method(proto, "fontcolor", _fontcolor, rt, 1)
    define_method(proto, "fontsize", _fontsize, rt, 1)
    define_method(proto, "link", _link, rt, 1)

    def String_ctor(this, args):
        return "" if not args else js_to_string(args[0])

    def _string_new(args):
        return JSStringObject("" if not args else js_to_string(args[0]), rt)

    ctor = NativeFunction(String_ctor, rt, "String", 1, ctor=_string_new)
    ctor.define("prototype", proto, DONT_ENUM)
    proto.define("constructor", ctor, DONT_ENUM)

    def _from_char_code(this, args):
        out = []
        for value in args:
            code = to_number(value)
            if isinstance(code, float) and math.isnan(code):
                code = 0
            out.append(chr(int(code) & 0xFFFF))
        return "".join(out)

    ctor.define("fromCharCode", NativeFunction(_from_char_code, rt, "fromCharCode", 1), DONT_ENUM)
    rt.set_global("String", ctor)
    rt.string_constructor = ctor


def _clamp_index(value, length, default):
    if value is UNDEFINED:
        return default
    n = to_integer(value)
    if isinstance(value, float) and math.isnan(value):
        return 0
    return max(0, min(n, length))


def _split_regexp(s, rx, limit, rt):
    """``String.prototype.split`` with a RegExp separator.

    JScript drops empty parts here (",a,,b,".split(/,/) is ["a","b"]), where
    ECMAScript keeps them; a *string* separator still keeps its empty parts.
    """
    out = JSArray(rt.array_prototype)
    pos = 0
    length = len(s)
    if length == 0:
        if rx._rx.match(""):
            return out
        out.items.append("")
        return out

    def add(part):
        if part != "":
            out.items.append(part)

    while pos < length:
        m = rx._rx.search(s, pos)
        if m is None:
            break
        if m.end() == pos and m.start() == pos:
            add(s[pos])
            pos += 1
            continue
        add(s[pos:m.start()])
        for g in m.groups():
            out.items.append(g if g is not None else UNDEFINED)
        pos = m.end()
        if len(out.items) >= limit:
            break
    if pos <= length:
        add(s[pos:])
    return JSArray(rt.array_prototype, out.items[:limit])


def _expand_replacement(template, match, subject):
    """Expand ``$&``, ``$1``.. ``$99``, ``$``` and ``$'`` in a replacement."""
    out = []
    i = 0
    n = len(template)
    while i < n:
        ch = template[i]
        if ch != "$" or i + 1 >= n:
            out.append(ch)
            i += 1
            continue
        nxt = template[i + 1]
        if nxt == "$":
            out.append("$")
            i += 2
        elif nxt == "&":
            out.append(match.group(0) if match else "")
            i += 2
        elif nxt == "`":
            out.append(subject[:match.start()] if match else "")
            i += 2
        elif nxt == "'":
            out.append(subject[match.end():] if match else "")
            i += 2
        elif nxt.isdigit():
            two = template[i + 1:i + 3]
            one = template[i + 1]
            if two.isdigit() and match is not None and int(two) <= (match.re.groups or 0):
                group = match.group(int(two))
                out.append(group if group is not None else "")
                i += 3
            elif match is not None and int(one) <= (match.re.groups or 0):
                group = match.group(int(one))
                out.append(group if group is not None else "")
                i += 2
            else:
                out.append(ch)
                i += 1
        else:
            out.append(ch)
            i += 1
    return "".join(out)


def _replace_regexp(s, rx, replacement, rt):
    def _sub(match):
        if isinstance(replacement, (JSFunction, NativeFunction)):
            call_args = [match.group(0)]
            for g in match.groups():
                call_args.append(g if g is not None else UNDEFINED)
            call_args.extend([match.start(), s])
            return js_to_string(replacement.call(UNDEFINED, call_args))
        return _expand_replacement(js_to_string(replacement), match, s)

    if "g" not in rx.flags:
        m = rx._rx.search(s)
        if m is None:
            return s
        return s[:m.start()] + _sub(m) + s[m.end():]
    return rx._rx.sub(_sub, s)


# ---------------------------------------------------------------------------
# Number / Boolean
# ---------------------------------------------------------------------------

_RADIX_DIGITS = "0123456789abcdefghijklmnopqrstuvwxyz"


def _number_radix_string(value, radix):
    """``Number.prototype.toString(radix)``, fractions included.

    JScript writes a fractional part in the target base too: ``(0.5).toString(2)``
    is ``0.1``.  The fraction is expanded by repeated multiplication until it
    either terminates or reaches double precision (52 bits of mantissa), which
    is where the binary digits of an IEEE double end.
    """
    if isinstance(value, float) and (math.isnan(value) or math.isinf(value)):
        return number_to_string(value)
    negative = value < 0
    value = abs(float(value))
    whole = int(value)
    out = []
    while whole:
        whole, rem = divmod(whole, radix)
        out.append(_RADIX_DIGITS[rem])
    integral = "".join(reversed(out)) or "0"
    frac = value - int(value)
    digits = []
    # 64 positions is enough for any double; trailing zeros are dropped.
    while frac and len(digits) < 64:
        frac *= radix
        digit = int(frac)
        digits.append(_RADIX_DIGITS[digit])
        frac -= digit
    text = integral + ("." + "".join(digits) if digits else "")
    return "-" + text if negative else text


def _install_number(rt):
    proto = rt.number_prototype

    def conv(this):
        if isinstance(this, JSNumberObject):
            return this.value
        if isinstance(this, bool):
            return 1 if this else 0
        if isinstance(this, (int, float)):
            return this
        raise JSError(rt.type_error("Number.prototype method called on incompatible value"))

    def _to_string(this, args):
        value = conv(this)
        radix = 10
        if args and args[0] is not UNDEFINED:
            radix = to_integer(args[0])
        if radix == 10:
            return number_to_string(value)
        if not (2 <= radix <= 36):
            raise JSError(rt.range_error("Number.prototype.toString: radix out of range"))
        return _number_radix_string(value, radix)

    def _value_of(this, args):
        return conv(this)

    def _to_fixed(this, args):
        value = float(conv(this))
        digits = to_integer(_arg(args, 0, 0))
        if digits < 0 or digits > 20:
            raise JSError(rt.range_error("Number.prototype.toFixed: precision out of range"))
        if math.isnan(value) or math.isinf(value):
            return number_to_string(value)
        # JScript rounds the *decimal* text of the number, not the exact binary
        # value: (2.5).toFixed(0) is 3 and (1.005).toFixed(2) is 1.01, where
        # Python's %f (which sees 1.00499999...) gives 1.00.
        exact = Decimal(repr(value))
        rounded = exact.quantize(Decimal(1).scaleb(-digits), rounding=ROUND_HALF_UP)
        return format(rounded, "f")

    def _to_exponential(this, args):
        value = float(conv(this))
        digits = _arg(args, 0)
        if digits is UNDEFINED:
            text = "%.17e" % value
            mantissa, exp = text.split("e")
            mantissa = mantissa.rstrip("0").rstrip(".")
            if mantissa == "":
                mantissa = "0"
            return "%se%s%d" % (mantissa, "+" if int(exp) >= 0 else "-", abs(int(exp)))
        d = to_integer(digits)
        if d < 0 or d > 20:
            raise JSError(rt.range_error("Number.prototype.toExponential: precision out of range"))
        text = "%.*e" % (d, value)
        mantissa, exp = text.split("e")
        # ECMAScript writes the exponent without zero padding: 1.23e+4.
        return "%se%s%d" % (mantissa, "+" if int(exp) >= 0 else "-", abs(int(exp)))

    def _to_precision(this, args):
        value = float(conv(this))
        if _arg(args, 0) is UNDEFINED:
            return number_to_string(value)
        p = to_integer(args[0])
        if p < 1 or p > 21:
            raise JSError(rt.range_error("Number.prototype.toPrecision: precision out of range"))
        if math.isnan(value) or math.isinf(value):
            return number_to_string(value)
        if value == 0:
            return "0" if p == 1 else "0." + "0" * (p - 1)
        # The exponent can tick over when rounding carries (9.99 -> 10.0).
        rounded = float("%.*e" % (p - 1, value))
        e = int(math.floor(math.log10(abs(rounded)))) if rounded else 0
        if e < -6 or e >= p:
            mantissa, exp = ("%.*e" % (p - 1, value)).split("e")
            return "%se%s%d" % (mantissa, "+" if int(exp) >= 0 else "-", abs(int(exp)))
        decimals = max(0, p - 1 - e)
        return "%.*f" % (decimals, value)

    define_method(proto, "toString", _to_string, rt, 1)
    define_method(proto, "toLocaleString", _to_string, rt, 1)
    define_method(proto, "valueOf", _value_of, rt)
    define_method(proto, "toFixed", _to_fixed, rt, 1)
    define_method(proto, "toExponential", _to_exponential, rt, 1)
    define_method(proto, "toPrecision", _to_precision, rt, 1)

    def Number_ctor(this, args):
        if not args:
            return 0
        return to_number(args[0])

    ctor = NativeFunction(Number_ctor, rt, "Number", 1,
                          ctor=lambda args: JSNumberObject(to_number(args[0]) if args else 0, rt))
    ctor.define("prototype", proto, DONT_ENUM)
    proto.define("constructor", ctor, DONT_ENUM)
    ctor.define("MAX_VALUE", 1.7976931348623157e308, DONT_ENUM)
    ctor.define("MIN_VALUE", 5e-324, DONT_ENUM)
    ctor.define("NaN", float("nan"), DONT_ENUM)
    ctor.define("POSITIVE_INFINITY", float("inf"), DONT_ENUM)
    ctor.define("NEGATIVE_INFINITY", float("-inf"), DONT_ENUM)
    rt.set_global("Number", ctor)

    bproto = rt.boolean_prototype

    def bconv(this):
        if isinstance(this, JSBooleanObject):
            return this.value
        if isinstance(this, bool):
            return this
        raise JSError(rt.type_error("Boolean.prototype method called on incompatible value"))

    define_method(bproto, "toString", lambda this, args: "true" if bconv(this) else "false", rt)
    define_method(bproto, "valueOf", lambda this, args: bconv(this), rt)

    def Boolean_ctor(this, args):
        return to_boolean(_arg(args, 0))

    bctor = NativeFunction(Boolean_ctor, rt, "Boolean", 1,
                           ctor=lambda args: JSBooleanObject(to_boolean(_arg(args, 0)), rt))
    bctor.define("prototype", bproto, DONT_ENUM)
    bproto.define("constructor", bctor, DONT_ENUM)
    rt.set_global("Boolean", bctor)


# ---------------------------------------------------------------------------
# RegExp
# ---------------------------------------------------------------------------

#: The match statics JScript exposes on the ``RegExp`` constructor itself.
_REGEXP_STATICS = ("$1", "$2", "$3", "$4", "$5", "$6", "$7", "$8", "$9",
                   "$&", "$`", "$'", "$_", "input", "lastMatch", "lastParen",
                   "leftContext", "rightContext", "index")


class _RegExpConstructor(NativeFunction):
    """``RegExp`` plus the legacy ``RegExp.$1`` / ``lastMatch`` statics.

    The statics live in ``rt.regexp_statics`` (they are per-runtime, like
    JScript's per-engine globals) and are read as properties of the
    constructor, so ``RegExp.$1`` works after ``exec``/``match``.
    """

    __slots__ = ("rt",)

    def __init__(self, fn, rt, name="", length=0, ctor=None):
        super().__init__(fn, rt, name, length, ctor=ctor)
        self.rt = rt

    def get(self, key, rt=None):
        if key in _REGEXP_STATICS:
            statics = self.rt.regexp_statics
            if key in ("leftContext", "rightContext"):
                alias = {"leftContext": "$`", "rightContext": "$'"}[key]
                return statics.get(alias, "")
            if key in statics:
                return statics[key]
            # JScript starts with all groups empty, not undefined.
            return ""
        return super().get(key, rt)


def _install_regexp(rt):
    proto = rt.regexp_prototype

    def ensure(this):
        if not isinstance(this, JSRegExp):
            raise JSError(rt.type_error("RegExp.prototype method called on incompatible value"))
        return this

    def _exec(this, args):
        rx = ensure(this)
        result = rx.exec(js_to_string(_arg(args, 0)))
        _update_statics(rt, rx, result, js_to_string(_arg(args, 0)))
        return result

    def _test(this, args):
        rx = ensure(this)
        result = rx.exec(js_to_string(_arg(args, 0)))
        _update_statics(rt, rx, result, js_to_string(_arg(args, 0)))
        return result is not NULL

    def _to_string(this, args):
        rx = ensure(this)
        return "/%s/%s" % (rx.pattern, rx.flags)

    def _compile(this, args):
        rx = ensure(this)
        pattern = _arg(args, 0)
        flags = _arg(args, 1)
        rx.pattern = js_to_string(pattern)
        rx.flags = js_to_string(flags) if flags is not UNDEFINED else ""
        rx._global = "g" in rx.flags
        rx.last_index = 0
        import re
        pyflags = 0
        if "i" in rx.flags:
            pyflags |= re.IGNORECASE
        if "m" in rx.flags:
            pyflags |= re.MULTILINE
        from .values import translate_regexp
        rx._rx = re.compile(translate_regexp(rx.pattern), pyflags)
        return rx

    define_method(proto, "exec", _exec, rt, 1)
    define_method(proto, "test", _test, rt, 1)
    define_method(proto, "toString", _to_string, rt)
    define_method(proto, "compile", _compile, rt, 2)

    def _get(name):
        def getter(this, args):
            rx = ensure(this)
            if name == "source":
                return rx.pattern
            if name == "global":
                return "g" in rx.flags
            if name == "ignoreCase":
                return "i" in rx.flags
            if name == "multiline":
                return "m" in rx.flags
            if name == "lastIndex":
                return rx.last_index
            return UNDEFINED
        return getter

    def RegExp_ctor(this, args):
        pattern = _arg(args, 0)
        flags = _arg(args, 1)
        if isinstance(pattern, JSRegExp):
            if flags is UNDEFINED:
                return pattern
            return rt.make_regexp(pattern.pattern, js_to_string(flags))
        pat = "" if pattern is UNDEFINED else js_to_string(pattern)
        fl = "" if flags is UNDEFINED else js_to_string(flags)
        return rt.make_regexp(pat, fl)

    ctor = _RegExpConstructor(RegExp_ctor, rt, "RegExp", 2,
                              ctor=lambda args: RegExp_ctor(None, args))
    ctor.define("prototype", proto, DONT_ENUM)
    proto.define("constructor", ctor, DONT_ENUM)
    rt.set_global("RegExp", ctor)
    rt.regexp_constructor = ctor


def _update_statics(rt, rx, result, subject):
    statics = rt.regexp_statics
    if result is NULL:
        statics["$1"] = ""
        return
    statics["$_"] = subject
    statics["input"] = subject
    for i in range(1, 10):
        value = result.items[i] if i < len(result.items) else ""
        statics["$%d" % i] = "" if value is UNDEFINED else js_to_string(value)
    statics["$&"] = js_to_string(result.items[0])
    statics["lastMatch"] = statics["$&"]
    if isinstance(result, JSArray):
        index = result.get("index")
        if isinstance(index, int) and index >= 0:
            statics["index"] = index
            statics["$`"] = subject[:index]
            statics["$'"] = subject[index + len(statics["$&"]):]
            statics["lastParen"] = statics.get("$1", "")


# ---------------------------------------------------------------------------
# Errors
# ---------------------------------------------------------------------------

def _install_errors(rt):
    def _to_string(this, args):
        if not isinstance(this, JSObject):
            return "Error"
        name = this.get("name")
        message = this.get("message")
        name_s = "Error" if name is UNDEFINED else js_to_string(name)
        message_s = "" if message is UNDEFINED else js_to_string(message)
        if not name_s:
            return message_s
        if not message_s:
            return name_s
        return name_s + ": " + message_s

    for proto in (rt.error_prototype, rt.eval_error_prototype,
                  rt.range_error_prototype, rt.reference_error_prototype,
                  rt.syntax_error_prototype, rt.type_error_prototype,
                  rt.uri_error_prototype):
        proto.define("name", "Error", DONT_ENUM)
        proto.define("message", "", DONT_ENUM)
        define_method(proto, "toString", _to_string, rt)

    def make_error_ctor(name):
        proto = rt._proto_for(name)

        def ctor_fn(this, args):
            obj = JSObject(proto, "Error")
            obj.define("name", name)
            # JScript's `Error(number, description)`: with two arguments the
            # first is the Windows error number, so `new Error(5, "d")` reads
            # number 5 and message/description "d".  With one argument it is
            # the message and `number` stays undefined, as on IIS.
            if len(args) >= 2:
                number = to_integer(args[0])
                text = js_to_string(args[1]) if args[1] is not UNDEFINED else ""
                obj.define("number", number)
                obj.define("description", text)
                obj.define("message", text)
            else:
                message = _arg(args, 0)
                text = "" if message is UNDEFINED else js_to_string(message)
                obj.define("message", text)
                obj.define("description", text)
            return obj

        fn = NativeFunction(ctor_fn, rt, name, 1, ctor=lambda args: ctor_fn(None, args))
        fn.define("prototype", proto, DONT_ENUM)
        proto.define("constructor", fn, DONT_ENUM)
        rt.set_global(name, fn)
        return fn

    rt.error_constructor = make_error_ctor("Error")
    for name in ("EvalError", "RangeError", "ReferenceError", "SyntaxError",
                 "TypeError", "URIError"):
        make_error_ctor(name)


# ---------------------------------------------------------------------------
# Math
# ---------------------------------------------------------------------------

def _install_math(rt):
    math_obj = JSObject(rt.object_prototype, "Math")
    constants = {
        "E": math.e, "LN10": math.log(10), "LN2": math.log(2),
        "LOG2E": 1 / math.log(2), "LOG10E": 1 / math.log(10),
        "PI": math.pi, "SQRT1_2": math.sqrt(0.5), "SQRT2": math.sqrt(2),
    }
    for name, value in constants.items():
        math_obj.define(name, value, DONT_ENUM)

    def unary(fn, nan_passthrough=True):
        def wrapper(this, args):
            x = to_number(_arg(args, 0))
            try:
                result = fn(float(x))
            except (ValueError, OverflowError):
                return float("nan")
            if isinstance(result, float) and result.is_integer() and abs(result) < 2 ** 53:
                return int(result)
            return result
        return wrapper

    math_obj.define("abs", NativeFunction(unary(abs), rt, "abs", 1), DONT_ENUM)
    math_obj.define("acos", NativeFunction(unary(math.acos), rt, "acos", 1), DONT_ENUM)
    math_obj.define("asin", NativeFunction(unary(math.asin), rt, "asin", 1), DONT_ENUM)
    math_obj.define("atan", NativeFunction(unary(math.atan), rt, "atan", 1), DONT_ENUM)
    math_obj.define("ceil", NativeFunction(unary(math.ceil), rt, "ceil", 1), DONT_ENUM)
    math_obj.define("cos", NativeFunction(unary(math.cos), rt, "cos", 1), DONT_ENUM)
    math_obj.define("exp", NativeFunction(unary(math.exp), rt, "exp", 1), DONT_ENUM)
    math_obj.define("floor", NativeFunction(unary(math.floor), rt, "floor", 1), DONT_ENUM)
    def _log(this, args):
        x = to_number(_arg(args, 0))
        # IEEE 754 log(0) is -infinity; Python's math.log raises instead.
        if x == 0:
            return float("-inf")
        if isinstance(x, float) and (math.isnan(x) or math.isinf(x)):
            return x if math.isinf(x) and x > 0 else float("nan")
        try:
            return math.log(float(x))
        except ValueError:
            return float("nan")

    math_obj.define("log", NativeFunction(_log, rt, "log", 1), DONT_ENUM)
    math_obj.define("sin", NativeFunction(unary(math.sin), rt, "sin", 1), DONT_ENUM)
    math_obj.define("sqrt", NativeFunction(unary(math.sqrt), rt, "sqrt", 1), DONT_ENUM)
    math_obj.define("tan", NativeFunction(unary(math.tan), rt, "tan", 1), DONT_ENUM)

    def _round(this, args):
        x = to_number(_arg(args, 0))
        if isinstance(x, float) and (math.isnan(x) or math.isinf(x)):
            return x
        # ECMAScript rounds .5 towards +Infinity.
        result = math.floor(x + 0.5)
        return int(result) if abs(result) < 2 ** 53 else result

    math_obj.define("round", NativeFunction(_round, rt, "round", 1), DONT_ENUM)

    def _atan2(this, args):
        y = to_number(_arg(args, 0))
        x = to_number(_arg(args, 1))
        if x == 0 and y == 0:
            return 0
        return math.atan2(y, x)

    math_obj.define("atan2", NativeFunction(_atan2, rt, "atan2", 2), DONT_ENUM)

    def _pow(this, args):
        base = to_number(_arg(args, 0))
        exp = to_number(_arg(args, 1))
        try:
            result = math.pow(float(base), float(exp))
        except (ValueError, OverflowError):
            return float("nan")
        if isinstance(result, float) and result.is_integer() and abs(result) < 2 ** 53:
            return int(result)
        return result

    math_obj.define("pow", NativeFunction(_pow, rt, "pow", 2), DONT_ENUM)

    def _max(this, args):
        if not args:
            return float("-inf")
        values = [to_number(a) for a in args]
        if any(isinstance(v, float) and math.isnan(v) for v in values):
            return float("nan")
        return max(values)

    def _min(this, args):
        if not args:
            return float("inf")
        values = [to_number(a) for a in args]
        if any(isinstance(v, float) and math.isnan(v) for v in values):
            return float("nan")
        return min(values)

    math_obj.define("max", NativeFunction(_max, rt, "max", 2), DONT_ENUM)
    math_obj.define("min", NativeFunction(_min, rt, "min", 2), DONT_ENUM)
    math_obj.define("random", NativeFunction(lambda this, args: random.random(), rt, "random", 0), DONT_ENUM)
    rt.set_global("Math", math_obj)
    rt.math_object = math_obj


# ---------------------------------------------------------------------------
# Global functions
# ---------------------------------------------------------------------------

_URI_SAFE_COMPONENT = set("ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789-_.!~*'()")
_URI_SAFE = _URI_SAFE_COMPONENT | set(";,/?:@&=+$#")


def encode_uri(text, safe):
    out = []
    for i, ch in enumerate(text):
        if ch in safe:
            out.append(ch)
        else:
            for byte in ch.encode("utf-8"):
                out.append("%%%02X" % byte)
    return "".join(out)


def decode_uri(text, plus_space=False):
    out = bytearray()
    i = 0
    n = len(text)
    while i < n:
        ch = text[i]
        if ch == "%" and i + 2 < n:
            try:
                byte = int(text[i + 1:i + 3], 16)
            except ValueError:
                out.extend(ch.encode("utf-8"))
                i += 1
                continue
            out.append(byte)
            i += 3
            continue
        out.extend(ch.encode("utf-8"))
        i += 1
    return out.decode("utf-8", errors="replace")


def escape_string(text):
    out = []
    for ch in text:
        if (ch.isalnum() and ord(ch) < 128) or ch in "@*_+-./":
            out.append(ch)
        elif ord(ch) < 256:
            out.append("%%%02X" % ord(ch))
        else:
            out.append("%%u%04X" % ord(ch))
    return "".join(out)


def unescape_string(text):
    out = []
    i = 0
    n = len(text)
    while i < n:
        ch = text[i]
        if ch == "%" and text[i + 1:i + 2] == "u" and i + 5 < n:
            try:
                out.append(chr(int(text[i + 2:i + 6], 16)))
                i += 6
                continue
            except ValueError:
                pass
        if ch == "%" and i + 2 < n:
            try:
                out.append(chr(int(text[i + 1:i + 3], 16)))
                i += 3
                continue
            except ValueError:
                pass
        out.append(ch)
        i += 1
    return "".join(out)


def _install_globals(rt):
    def _parse_int(this, args):
        text = js_to_string(_arg(args, 0)).lstrip()
        radix = _arg(args, 1)
        sign = 1
        if text and text[0] in "+-":
            if text[0] == "-":
                sign = -1
            text = text[1:]
        strip_radix = radix is UNDEFINED or to_integer(radix) == 0
        r = 10
        if not (radix is UNDEFINED or to_integer(radix) == 0):
            r = to_integer(radix)
            if r < 2 or r > 36:
                return float("nan")
        if text[:2].lower() == "0x" and (strip_radix or r == 16):
            text = text[2:]
            r = 16
        elif strip_radix and len(text) > 1 and text[0] == "0":
            # JScript kept the original octal rule when no radix is given:
            # parseInt("010") is 8 and parseInt("08") is 0 (the parse stops at
            # the first invalid octal digit).  ES5 dropped this.
            r = 8
        digits = "0123456789abcdefghijklmnopqrstuvwxyz"[:r]
        value = 0
        consumed = 0
        for ch in text.lower():
            if ch not in digits:
                break
            value = value * r + digits.index(ch)
            consumed += 1
        if consumed == 0:
            return float("nan")
        return sign * value

    def _parse_float(this, args):
        text = js_to_string(_arg(args, 0)).lstrip()
        import re as _re
        m = _re.match(r"[+-]?(?:Infinity|(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)", text)
        if not m:
            return float("nan")
        token = m.group(0)
        if "Infinity" in token:
            return float("-inf") if token.startswith("-") else float("inf")
        value = float(token)
        if value.is_integer() and abs(value) < 2 ** 53:
            return int(value)
        return value

    def _is_nan(this, args):
        n = to_number(_arg(args, 0))
        return isinstance(n, float) and math.isnan(n)

    def _is_finite(this, args):
        n = to_number(_arg(args, 0))
        if isinstance(n, float) and (math.isnan(n) or math.isinf(n)):
            return False
        return True

    def _eval(this, args):
        source = _arg(args, 0)
        if not isinstance(source, str):
            return source
        return rt.eval_source(source, rt.global_env, filename="eval")

    rt.eval_function = NativeFunction(_eval, rt, "eval", 1)

    def _create_object(name):
        hook = getattr(rt, "asp_create_object", None)
        if hook is None:
            raise JSError(rt.error_object(
                "Error", "Automation server can't create object: %s" % name))
        try:
            return hook(name)
        except VBScriptRuntimeError as exc:
            # Keep the COM number IIS reports (0x800401F3 for an unknown
            # ProgID) so `catch (e) { e.number }` sees the real value.
            raise JSError(rt.host_error(exc)) from None

    def _active_x_object(this, args):
        return _create_object(js_to_string(_arg(args, 0)))

    def _get_object(this, args):
        return _create_object(js_to_string(_arg(args, 0)) if args else "")

    def _script_engine_version(this, args):
        return 5

    def _enumerator(this, args):
        return rt.make_enumerator(_arg(args, 0))

    def _vbarray(this, args):
        return rt.make_vbarray(_arg(args, 0))

    globals_to_set = {
        "parseInt": NativeFunction(_parse_int, rt, "parseInt", 2),
        "parseFloat": NativeFunction(_parse_float, rt, "parseFloat", 1),
        "isNaN": NativeFunction(_is_nan, rt, "isNaN", 1),
        "isFinite": NativeFunction(_is_finite, rt, "isFinite", 1),
        "eval": rt.eval_function,
        "escape": NativeFunction(lambda this, args: escape_string(js_to_string(_arg(args, 0))), rt, "escape", 1),
        "unescape": NativeFunction(lambda this, args: unescape_string(js_to_string(_arg(args, 0))), rt, "unescape", 1),
        "encodeURI": NativeFunction(lambda this, args: encode_uri(js_to_string(_arg(args, 0)), _URI_SAFE), rt, "encodeURI", 1),
        "encodeURIComponent": NativeFunction(lambda this, args: encode_uri(js_to_string(_arg(args, 0)), _URI_SAFE_COMPONENT), rt, "encodeURIComponent", 1),
        "decodeURI": NativeFunction(lambda this, args: decode_uri(js_to_string(_arg(args, 0))), rt, "decodeURI", 1),
        "decodeURIComponent": NativeFunction(lambda this, args: decode_uri(js_to_string(_arg(args, 0))), rt, "decodeURIComponent", 1),
        "ActiveXObject": NativeFunction(_active_x_object, rt, "ActiveXObject", 1,
                                     ctor=lambda args: _active_x_object(None, args)),
        "GetObject": NativeFunction(_get_object, rt, "GetObject", 1),
        "Enumerator": NativeFunction(_enumerator, rt, "Enumerator", 1,
                                     ctor=lambda args: _enumerator(None, args)),
        "VBArray": NativeFunction(_vbarray, rt, "VBArray", 1,
                                  ctor=lambda args: _vbarray(None, args)),
        "ScriptEngine": NativeFunction(lambda this, args: "JScript", rt, "ScriptEngine", 0),
        "ScriptEngineMajorVersion": NativeFunction(_script_engine_version, rt, "ScriptEngineMajorVersion", 0),
        "ScriptEngineMinorVersion": NativeFunction(lambda this, args: 8, rt, "ScriptEngineMinorVersion", 0),
        "ScriptEngineBuildVersion": NativeFunction(lambda this, args: 17387, rt, "ScriptEngineBuildVersion", 0),
        "NaN": float("nan"),
        "Infinity": float("inf"),
        "undefined": UNDEFINED,
    }
    for name, value in globals_to_set.items():
        rt.globals.props[name] = value
