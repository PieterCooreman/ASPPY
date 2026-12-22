"""Bridge between the JScript engine and the ASP object model.

This module makes JScript a first-class citizen of an ASPPY page:

* ``Response``, ``Request``, ``Server``, ``Session``, ``Application``, ``Err``
  and friends become JScript globals, backed by the very same Python objects
  the VBScript engine uses, so a page cannot tell the two apart.
* VBScript procedures and variables are visible to JScript (and vice versa):
  a page can define ``Function Foo`` in VBScript and call ``Foo()`` from a
  ``<script runat="server" language="JScript">`` block, which is exactly the
  mixed-language programming IIS allows.
* Errors are converted into ASPPY's error model, so the standard ASP error
  page reports the JScript line number and source line.
"""

from __future__ import annotations

import builtins as _py_builtins

from ..vb_errors import ErrorDef, VBScriptError
from ..vm.values import VBArray, VBEmpty, VBNothing, VBNull
from .runtime import Runtime
from .values import (
    DONT_ENUM, JSError, JSParseError, JSArray, JSFunction, JSObject,
    NativeFunction, NULL, UNDEFINED, js_to_string, to_object,
)

#: Programmatic identifiers that must never leak into the JScript global scope.
_HIDDEN_PREFIX = "_"

#: Methods whose arguments are rendered the way JScript would render them
#: (``Response.Write(true)`` must print ``true``, not ``-1``).
_DISPLAY_METHODS = {"write", "addheader", "appendtolog"}


# ---------------------------------------------------------------------------
# Errors
# ---------------------------------------------------------------------------

_JSCRIPT_ERROR_NUMBERS = {
    "ReferenceError": (0x800A1391, "Microsoft JScript runtime error"),
    "TypeError": (0x800A138F, "Microsoft JScript runtime error"),
    "RangeError": (0x800A1393, "Microsoft JScript runtime error"),
    "SyntaxError": (0x800A03EA, "Microsoft JScript compilation error"),
    "URIError": (0x800A1395, "Microsoft JScript runtime error"),
    "EvalError": (0x800A1394, "Microsoft JScript runtime error"),
    "Error": (0x800A139E, "Microsoft JScript runtime error"),
}


class JScriptError(VBScriptError):
    """A JScript failure rendered by ASPPY's error page."""

    def __init__(self, description, number=0x800A139E, category="Microsoft JScript runtime error",
                 line=0, column=0, source=""):
        super().__init__(ErrorDef(number & 0xFFFFFFFF if number < 0 else number,
                                  "%08X" % (number & 0xFFFFFFFF), description))
        self.asp_category = category
        self.js_line = line
        self.js_column = column
        self.js_source = source


def error_from_js(exc: JSError, filename="", source=""):
    """Translate a thrown JScript value into an ASP error."""
    value = exc.value
    name = "Error"
    message = ""
    if isinstance(value, JSObject):
        raw_name = value.get("name")
        raw_message = value.get("message")
        name = "Error" if raw_name is UNDEFINED else js_to_string(raw_name)
        message = "" if raw_message is UNDEFINED else js_to_string(raw_message)
    else:
        message = js_to_string(value)
        if message == "undefined":
            message = "Undefined error"
    number, category = _JSCRIPT_ERROR_NUMBERS.get(name, _JSCRIPT_ERROR_NUMBERS["Error"])
    description = message or name
    err = JScriptError(description, number, category,
                       line=exc.js_line or 0, column=0, source=source)
    if filename:
        setattr(err, 'asp_file', filename)
    if exc.js_line:
        setattr(err, 'asp_start_line', exc.js_line)
        setattr(err, 'asp_start_col', 1)
    if source:
        setattr(err, 'asp_source_block', source)
    return err


def compilation_error_from_js(exc: JSParseError, filename="", line=1, source=""):
    err = JScriptError(str(exc), 0x800A03EA, "Microsoft JScript compilation error",
                       line=line, source=source)
    if filename:
        setattr(err, 'asp_file', filename)
    setattr(err, 'asp_start_line', line)
    setattr(err, 'asp_start_col', 1)
    if source:
        setattr(err, 'asp_source_block', source)
    return err


# ---------------------------------------------------------------------------
# Value conversion
# ---------------------------------------------------------------------------

class HostObject(JSObject):
    """A JScript view of an ASP (Python) object.

    Member lookup is case-insensitive and lazy, so ``Response.write``,
    ``Response.Write`` and ``Response.WRITE`` all work - JScript is
    case-sensitive, but COM objects it talks to are not, and IIS behaves this
    way for the ASP intrinsics.
    """

    __slots__ = ("target", "rt", "_methods", "_names", "_display")

    def __init__(self, target, rt):
        name = type(target).__name__
        super().__init__(rt.object_prototype, name)
        self.target = target
        self.rt = rt
        self._methods = {}
        self._names = None
        self._display = None

    # -- helpers -----------------------------------------------------------
    def _resolve(self, key):
        if not key or key.startswith(_HIDDEN_PREFIX):
            return None
        if self._names is None:
            names = {}
            try:
                for attr in dir(self.target):
                    if attr.startswith(_HIDDEN_PREFIX):
                        continue
                    names.setdefault(attr.lower(), attr)
            except Exception:
                pass
            self._names = names
        return self._names.get(key.lower())

    def _is_display_target(self):
        return type(self.target).__name__ in ("Response",) and True

    # -- JSObject protocol -------------------------------------------------
    def get(self, key, rt=None):
        if key in self.props:
            return self.props[key]
        real = self._resolve(key)
        if real is None:
            return UNDEFINED
        try:
            value = getattr(self.target, real)
        except Exception:
            return UNDEFINED
        if callable(value):
            return self._method(real, value)
        return to_js(value, self.rt)

    def _method(self, name, func):
        wrapper = self._methods.get(name)
        if wrapper is not None:
            return wrapper
        display = self._is_display_target() and name.lower() in _DISPLAY_METHODS
        rt = self.rt

        def invoke(this, args):
            py_args = [to_py(a, rt, display=display) for a in args]
            if name.lower() == "binarywrite" and len(py_args) == 1 and isinstance(py_args[0], str):
                py_args[0] = py_args[0].encode("latin-1", "replace")
            try:
                result = func(*py_args)
            except TypeError as exc:
                raise JSError(rt.type_error(
                    "%s: %s" % (name, exc))) from None
            return to_js(result, rt)

        wrapper = NativeFunction(invoke, rt, name)
        self._methods[name] = wrapper
        return wrapper

    def put(self, key, value, rt=None):
        py_value = to_py(value, self.rt)
        setter = getattr(self.target, "__vbs_index_set__", None)
        real = self._resolve(key)
        if real is not None:
            try:
                setattr(self.target, real, py_value)
                return
            except Exception:
                pass
        if setter is not None:
            try:
                setter(key, py_value)
                return
            except Exception:
                pass
        if real is None and hasattr(self.target, "Item"):
            try:
                self.target.Item(key, py_value)
                return
            except Exception:
                pass

    def has_own(self, key):
        return key in self.props or self._resolve(key) is not None

    def has_property(self, key):
        return self.has_own(key) or super().has_property(key)

    def js_host_call(self, this_value, args, rt):
        """The host object itself is callable (collections: ``Request("x")``)."""
        target = self.target
        index_get = getattr(target, "__vbs_index_get__", None)
        rt_ = self.rt
        if index_get is not None:
            py_args = [to_py(a, rt_) for a in args]
            if not py_args:
                return to_js(target, rt_)
            try:
                if len(py_args) == 1:
                    return to_js(index_get(py_args[0]), rt_)
                return to_js(index_get(py_args), rt_)
            except Exception as exc:
                raise JSError(rt_.error(js_to_string(exc))) from None
        if callable(target):
            try:
                return to_js(target(*[to_py(a, rt_) for a in args]), rt_)
            except Exception as exc:
                raise JSError(rt_.error(js_to_string(exc))) from None
        raise JSError(rt_.type_error("%s is not a function" % type(target).__name__))

    def js_host_index_set(self, key, value, rt):
        """``Session("k") = v`` / ``Application("k") = v``."""
        py_key = to_py(key, self.rt)
        py_value = to_py(value, self.rt)
        setter = getattr(self.target, "__vbs_index_set__", None)
        if setter is not None:
            setter(py_key, py_value)
            return True
        contents = getattr(self.target, "Contents", None)
        if contents is not None:
            contents_setter = getattr(contents, "__vbs_index_set__", None)
            if contents_setter is not None:
                contents_setter(py_key, py_value)
                return True
            try:
                contents.Item(py_key, py_value)
                return True
            except Exception:
                pass
        item = getattr(self.target, "Item", None)
        if item is not None:
            try:
                item(py_key, py_value)
                return True
            except Exception:
                pass
        return False

    def js_host_values(self):
        target = self.target
        values = getattr(target, "Items", None)
        if callable(values):
            try:
                return [to_js(v, self.rt) for v in values()]
            except Exception:
                return None
        if isinstance(target, dict):
            return [to_js(v, self.rt) for v in target.values()]
        return None

    def js_host_keys(self):
        """Keys, for ``new Enumerator(collection)``.

        Classic ASP's For Each walks the KEYS of a collection, so an Enumerator
        over ``Request.Form`` has to yield names, not values.
        """
        target = self.target
        if isinstance(target, (str, bytes, dict)) or isinstance(target, JSObject):
            return None
        if not hasattr(target, "__iter__"):
            return None
        try:
            return [to_js(k, self.rt) for k in target]
        except Exception:
            return None

    def enumerable_keys(self):
        keys = list(self.props.keys())
        if self._names is None:
            self._resolve("__probe__")
        for lower, real in (self._names or {}).items():
            if real in keys:
                continue
            keys.append(real)
        return keys

    def __repr__(self):
        return "<HostObject %s>" % type(self.target).__name__


def to_js(value, rt, _seen=None):
    """Convert a Python/ASP value into a JScript value."""
    if value is None or value is VBNull:
        return NULL
    if value is VBEmpty:
        return UNDEFINED
    if value is VBNothing:
        return NULL
    if isinstance(value, JSObject) and isinstance(value, (JSFunction, NativeFunction, HostObject)):
        return value
    if isinstance(value, bool):
        return value
    if isinstance(value, int):
        return int(value)
    if isinstance(value, float):
        return float(value)
    if isinstance(value, str):
        # ASPPY's collections hand back str subclasses (IStringList) that also
        # behave as iterables; the engine needs plain str semantics.
        return str(value)
    if isinstance(value, (bytes, bytearray)):
        return bytes(value).decode("latin-1", "replace")
    if isinstance(value, list):
        arr = JSArray(rt.array_prototype)
        arr.items = [to_js(v, rt) for v in value]
        return arr
    if isinstance(value, tuple):
        arr = JSArray(rt.array_prototype)
        arr.items = [to_js(v, rt) for v in value]
        return arr
    if isinstance(value, dict):
        obj = JSObject(rt.object_prototype)
        for k, v in value.items():
            obj.props[str(k)] = to_js(v, rt)
        return obj
    if isinstance(value, VBArray):
        arr = JSArray(rt.array_prototype)
        try:
            upper = value.ubound(1)
        except Exception:
            upper = -1
        for i in range(upper + 1):
            try:
                arr.items.append(to_js(value.__vbs_index_get__(i), rt))
            except Exception:
                arr.items.append(UNDEFINED)
        return arr
    if isinstance(value, JSObject):
        return value
    if callable(value) and not hasattr(value, "__dict__"):
        return NativeFunction(lambda this, args: to_js(value(*[to_py(a, rt) for a in args]), rt),
                              rt, getattr(value, "__name__", "native"))
    wrapper = rt.host_object(value)
    return wrapper


def to_py(value, rt=None, display=False):
    """Convert a JScript value into what the ASP object model expects."""
    if value is UNDEFINED:
        return VBEmpty
    if value is NULL:
        return VBNull
    if isinstance(value, bool):
        if display:
            return "true" if value else "false"
        return -1 if value else 0
    if isinstance(value, (int, float)):
        return value
    if isinstance(value, str):
        return value
    if isinstance(value, bytes):
        return value
    if isinstance(value, JSArray):
        items = [to_py(v, rt) for v in value.to_pylist()]
        arr = VBArray([len(items) - 1])
        for i, item in enumerate(items):
            try:
                arr.__vbs_index_set__(i, item)
            except Exception:
                pass
        return arr
    if isinstance(value, HostObject):
        return value.target
    if isinstance(value, (JSFunction, NativeFunction)):
        return value
    if isinstance(value, JSObject):
        if display:
            return js_to_string(value)
        # A plain script object handed to a COM call: expose its members like
        # a COM dispatch would.
        return _DispatchObject(value, rt)
    if hasattr(value, "target"):
        return value.target
    return value


class _DispatchObject:
    """Lets VBScript/COM code read members of a JScript object by name."""

    def __init__(self, obj, rt):
        self._obj = obj
        self._rt = rt

    def __vbs_index_get__(self, key):
        return to_py(self._obj.get(js_to_string(key), self._rt), self._rt)

    def __vbs_index_set__(self, key, value):
        self._obj.put(js_to_string(key), to_js(value, self._rt), self._rt)

    def __getattr__(self, name):
        value = self._obj.get(name, self._rt)
        if value is UNDEFINED:
            raise AttributeError(name)
        return to_py(value, self._rt)

    def __str__(self):
        return js_to_string(self._obj)

    def __vbs_typename__(self):
        return "JScriptTypeInfo"
