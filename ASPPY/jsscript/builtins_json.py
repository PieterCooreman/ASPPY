"""``JSON`` object for JScript pages (ES5; JScript 5.8 on modern Windows too)."""

from __future__ import annotations

import json
import math

from .values import (
    DONT_ENUM, JSError, JSArray, JSFunction, JSObject, NativeFunction, NULL,
    UNDEFINED, js_to_string, number_to_string, to_string,
)


def _from_python(value, rt):
    if value is None:
        return NULL
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        if isinstance(value, float) and (math.isnan(value) or math.isinf(value)):
            return NULL
        return value
    if isinstance(value, str):
        return value
    if isinstance(value, list):
        arr = JSArray(rt.array_prototype)
        arr.items = [_from_python(v, rt) for v in value]
        return arr
    if isinstance(value, dict):
        obj = JSObject(rt.object_prototype)
        for key, item in value.items():
            obj.props[str(key)] = _from_python(item, rt)
        return obj
    return UNDEFINED


def quote_string(text):
    out = ['"']
    for ch in text:
        code = ord(ch)
        if ch == '"':
            out.append('\\"')
        elif ch == "\\":
            out.append("\\\\")
        elif ch == "\b":
            out.append("\\b")
        elif ch == "\f":
            out.append("\\f")
        elif ch == "\n":
            out.append("\\n")
        elif ch == "\r":
            out.append("\\r")
        elif ch == "\t":
            out.append("\\t")
        elif code < 0x20:
            out.append("\\u%04x" % code)
        else:
            out.append(ch)
    out.append('"')
    return "".join(out)


def _stringify(value, rt, seen, indent, gap, top=False):
    if value is UNDEFINED:
        return None
    if value is NULL:
        return "null"
    if isinstance(value, bool):
        return "true" if value else "false"
    if isinstance(value, (int, float)):
        if isinstance(value, float) and (math.isnan(value) or math.isinf(value)):
            return "null"
        return number_to_string(value)
    if isinstance(value, str):
        return quote_string(value)
    if isinstance(value, (JSFunction, NativeFunction)):
        return None
    if isinstance(value, JSObject):
        to_json = value.get("toJSON")
        if isinstance(to_json, (JSFunction, NativeFunction)):
            return _stringify(to_json.call(value, []), rt, seen, indent, gap)
    if isinstance(value, JSObject):
        if id(value) in seen:
            raise JSError(rt.type_error("JSON.stringify: circular structure"))
        seen = seen | {id(value)}
        if isinstance(value, JSArray):
            parts = []
            for item in value.items:
                text = _stringify(item, rt, seen, indent, gap)
                parts.append("null" if text is None else text)
            if not parts:
                return "[]"
            if gap:
                inner = (indent + gap)
                return "[\n" + inner + (",\n" + inner).join(_pad(parts, indent + gap)) + "\n" + indent + "]"
            return "[" + ",".join(parts) + "]"
        parts = []
        for key in value.enumerable_keys():
            text = _stringify(value.get(key, rt), rt, seen, indent, gap)
            if text is None:
                continue
            if gap:
                parts.append(quote_string(key) + ": " + text)
            else:
                parts.append(quote_string(key) + ":" + text)
        if not parts:
            return "{}"
        if gap:
            inner = indent + gap
            return "{\n" + inner + (",\n" + inner).join(_pad(parts, inner)) + "\n" + indent + "}"
        return "{" + ",".join(parts) + "}"
    return None


def _pad(parts, prefix):
    """Indent continuation lines of already-rendered fragments."""
    out = []
    for part in parts:
        out.append(part.replace("\n", "\n" + prefix))
    return out


def install_json(rt):
    json_obj = JSObject(rt.object_prototype, "JSON")

    def _parse(this, args):
        text = js_to_string(args[0]) if args else "undefined"
        try:
            data = json.loads(text)
        except Exception as exc:
            raise JSError(rt.syntax_error("JSON.parse: %s" % exc)) from None
        value = _from_python(data, rt)
        reviver = args[1] if len(args) > 1 else UNDEFINED
        if isinstance(reviver, (JSFunction, NativeFunction)):
            holder = JSObject(rt.object_prototype)
            holder.props[""] = value
            return _revive(holder, "", reviver, rt)
        return value

    def _stringify_js(this, args):
        value = args[0] if args else UNDEFINED
        gap = ""
        if len(args) > 2 and args[2] is not UNDEFINED:
            space = args[2]
            if isinstance(space, (int, float)):
                count = min(10, int(space))
                gap = " " * max(0, count)
            elif isinstance(space, str):
                gap = space[:10]
        replacer = args[1] if len(args) > 1 else UNDEFINED
        if isinstance(replacer, (JSFunction, NativeFunction)):
            holder = JSObject(rt.object_prototype)
            holder.props[""] = value
            value = _apply_replacer(holder, "", replacer, rt)
        text = _stringify(value, rt, frozenset(), "", gap)
        return "undefined" if text is None else text

    json_obj.define("parse", NativeFunction(_parse, rt, "parse", 2), DONT_ENUM)
    json_obj.define("stringify", NativeFunction(_stringify_js, rt, "stringify", 3), DONT_ENUM)
    rt.set_global("JSON", json_obj)


def _revive(holder, key, reviver, rt):
    value = holder.get(key, rt)
    if isinstance(value, JSArray):
        for i, item in enumerate(list(value.items)):
            new = _revive(value, str(i), reviver, rt)
            value.items[i] = UNDEFINED if new is UNDEFINED else new
    elif isinstance(value, JSObject):
        for k in list(value.enumerable_keys()):
            new = _revive(value, k, reviver, rt)
            if new is UNDEFINED:
                value.props.pop(k, None)
            else:
                value.props[k] = new
    return reviver.call(holder, [key, value])


def _apply_replacer(holder, key, replacer, rt):
    value = holder.get(key, rt)
    value = replacer.call(holder, [key, value])
    if isinstance(value, JSArray):
        arr = JSArray(rt.array_prototype)
        for i in range(len(value.items)):
            arr.items.append(_apply_replacer(value, str(i), replacer, rt))
        return arr
    if isinstance(value, JSObject):
        obj = JSObject(rt.object_prototype)
        for k in value.enumerable_keys():
            obj.props[k] = _apply_replacer(value, k, replacer, rt)
        return obj
    return value
