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
import datetime as _datetime

from ..vb_errors import ErrorDef, VBScriptError
from ..vm.values import VBArray, VBEmpty, VBNothing, VBNull
from .runtime import Runtime
from .values import (
    DONT_ENUM, JSError, JSParseError, JSArray, JSDateVariant, JSFunction,
    JSObject, JSStringObject, NativeFunction, NULL, UNDEFINED, js_to_string,
    to_object,
)

#: Python types that stand for a COM date field.
_DATE_TYPES = (_datetime.datetime, _datetime.date)


def _vb_date_ms(value):
    """Milliseconds since the epoch for an ADO date, read as local time."""
    from .builtins_date import _naive_ms
    if not isinstance(value, _datetime.datetime):
        value = _datetime.datetime(value.year, value.month, value.day)
    if value.tzinfo is not None:
        return value.timestamp() * 1000.0
    return _naive_ms(value.replace(microsecond=value.microsecond // 1000 * 1000))

#: Programmatic identifiers that must never leak into the JScript global scope.
_HIDDEN_PREFIX = "_"

#: Methods whose arguments are rendered the way IIS renders them: a JScript
#: ``true`` reaches the COM call as a VARIANT bool and prints ``True`` (VB
#: formatting, not ``true``), and a JScript array prints through its default
#: member (``1,2``), not as a safe array.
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
        lower = key.lower()
        # A COM object with a default member (an ADO Field's Value, a request
        # collection's raw text) converts to that member when JScript needs a
        # primitive: `rs("qty") + 1` is 4, `String(rs("n"))` is the value.
        if lower in ("valueof", "tostring") and self._default_member():
            return self._default_method(lower)
        real = self._resolve(key)
        if real is None:
            # Some bridged objects resolve members lazily through __getattr__
            # (a JScript object written to Session and read back), so dir()
            # cannot see them; ask the object itself as a last resort.
            if key.startswith(_HIDDEN_PREFIX):
                return UNDEFINED
            js_get = getattr(self.target, "__js_get__", None)
            if js_get is not None:
                return js_get(key, self.rt)
            try:
                value = getattr(self.target, key)
            except Exception:
                return UNDEFINED
        else:
            try:
                value = getattr(self.target, real)
            except Exception:
                return UNDEFINED
        # VBEmpty/VBNull/VBNothing are sentinels that happen to be callable;
        # they must reach JScript as undefined/null, not as native functions.
        if value is VBNull or value is VBNothing:
            return NULL
        if value is VBEmpty:
            return UNDEFINED
        if callable(value):
            return self._method(real, value)
        return to_js(value, self.rt)

    def _default_member(self):
        """The COM default member name of the wrapped object, if any."""
        return getattr(type(self.target), "__vbs_default__", None)

    def _default_js_value(self):
        """The target's default member, converted for JScript."""
        try:
            value = getattr(self.target, self._default_member())
        except Exception:
            return UNDEFINED
        if value is VBNull or value is VBNothing:
            return NULL
        if value is VBEmpty:
            return UNDEFINED
        js = to_js(value, self.rt)
        return js

    def _default_method(self, name):
        wrapper = self._methods.get(name)
        if wrapper is not None:
            return wrapper
        rt = self.rt

        def value_of(this, args):
            value = self._default_js_value()
            return "" if value is UNDEFINED else value

        def to_string(this, args):
            return js_to_string(self._default_js_value())

        wrapper = NativeFunction(value_of if name == "valueof" else to_string, rt, name)
        self._methods[name] = wrapper
        return wrapper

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
        js_put = getattr(self.target, "__js_put__", None)
        if js_put is not None:
            # The target is a JScript object (round-tripped through Session or
            # a Dictionary): keep the value as a JS value so `o.flag = true`
            # reads back as `true` and not as VBScript's -1.
            js_put(key, value, self.rt)
            return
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
        """The host object itself is callable (collections: ``Request("x")``).

        ``__js_index_get__`` wins when the object defines it: on IIS a JScript
        page sees ``rs("f")`` as the ADO Field (so ``.Value`` works) and a
        missing request key as Empty (``undefined``), while VBScript keeps
        seeing the default member.
        """
        target = self.target
        rt_ = self.rt
        for attr in ("__js_index_get__", "__vbs_index_get__"):
            index_get = getattr(target, attr, None)
            if index_get is None:
                continue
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


def _is_string_list(value):
    """True for ASPPY's IStringList (a str that also knows its parts)."""
    return isinstance(value, str) and hasattr(value, "_values")


class _StringListItem(JSStringObject):
    """An ``IStringList`` seen from JScript (see ``string_list_object``)."""

    __slots__ = ("_values",)

    def __init__(self, value, rt):
        super().__init__(str(value), rt)
        self._values = list(getattr(value, "_values", None) or [])

    def js_host_call(self, this_value, args, rt):
        # `Request.QueryString("a")(1)` - calling the item indexes it, the way
        # the default member does from VBScript.
        if not args:
            return str(self)
        try:
            index = int(to_py(args[0], rt))
        except Exception:
            return UNDEFINED
        if 1 <= index <= len(self._values):
            return self._values[index - 1]
        return UNDEFINED

    def js_host_values(self):
        """What ``new Enumerator(item)`` walks: the individual values."""
        return list(self._values)


class _MissingStringListItem(JSObject):
    """The item JScript gets for a key that is in no collection.

    IIS does not hand back ``undefined`` here; it hands back the collection
    item, which is empty: ``typeof`` is "object", ``.Count`` is 0,
    ``String(item)`` is "undefined" and it equals neither ``null`` nor
    ``undefined``.  Pages rely on all four (``if (q == null)`` guards and
    ``q.Count`` loops), so the empty item is modelled rather than faked with a
    primitive.
    """

    def __init__(self, rt):
        super().__init__(rt.object_prototype, "IStringList")
        text = NativeFunction(lambda this, args: "undefined", rt, "toString")
        self.props["Count"] = 0
        self.props["Item"] = self
        self.props["toString"] = text
        self.props["valueOf"] = text

    def js_host_call(self, this_value, args, rt):
        # `Request.QueryString("missing")(1)` - nothing to index.
        return UNDEFINED


def string_list_object(value, rt):
    """JScript view of an ``IStringList``.

    IIS hands JScript the COM collection item, not a bare BSTR: it still
    compares and renders as the joined string, but ``.Count`` and the 1-based
    ``.Item(i)`` are there too. Modelled as a String object so ``typeof`` is
    "object" like IIS, while ``String(x)``, ``x == "a, b"`` and ``x + ""`` all
    keep working.  An EMPTY item (missing key) is not a string at all - see
    :class:`_MissingStringListItem`.
    """
    if not getattr(value, "_values", None):
        return _MissingStringListItem(rt)
    obj = _StringListItem(value, rt)
    values = obj._values
    obj.props["Count"] = len(values)
    # `Item` is a parameterised property on IIS, so JScript sees the item
    # itself: `q.Item` renders as the value and `q.Item(1)` indexes it.  A
    # plain method wrapper made `q.Item` a function, which no IIS page expects.
    obj.props["Item"] = obj
    return obj


class JSVBArray(JSArray):
    """The JScript view of a VBScript safe array.

    COM members that VBScript reads as properties are methods from JScript -
    ``d.Keys()`` and ``d.Items()`` - so calling such an array hands it back
    unchanged; plain indexing, ``length`` and ``new Enumerator(...)`` work as
    they do for any array.
    """

    __slots__ = ()

    def js_host_call(self, this_value, args, rt):
        return self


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
    if _is_string_list(value):
        return string_list_object(value, rt)
    if isinstance(value, str):
        # ASPPY's collections hand back str subclasses (IStringList) that also
        # behave as iterables; the engine needs plain str semantics.
        return str(value)
    if isinstance(value, _DATE_TYPES):
        # An ADO date field is a VT_DATE on IIS: typeof "date", printable as a
        # date, and accepted by new Date(value).
        return JSDateVariant(_vb_date_ms(value), rt)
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
        arr = JSVBArray(rt.array_prototype)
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


def _is_js_date(value):
    """True for a JScript ``Date`` (built in the engine, not by this module)."""
    from .builtins_date import JSDate
    return isinstance(value, JSDate)


def to_py(value, rt=None, display=False):
    """Convert a JScript value into what the ASP object model expects."""
    if value is UNDEFINED:
        return VBEmpty
    if value is NULL:
        return VBNull
    if isinstance(value, bool):
        if display:
            return "True" if value else "False"
        return -1 if value else 0
    if isinstance(value, (int, float)):
        return value
    if isinstance(value, str):
        return value
    if isinstance(value, bytes):
        return value
    if isinstance(value, JSArray):
        if display:
            # `Response.Write([1,2])` prints "1,2" on IIS: the array reaches the
            # COM call as a dispatch and Response.Write uses its default member.
            return js_to_string(value)
        items = [to_py(v, rt) for v in value.to_pylist()]
        arr = JSArrayToVB([len(items) - 1])
        for i, item in enumerate(items):
            try:
                arr.__vbs_index_set__(i, item)
            except Exception:
                pass
        return arr
    if isinstance(value, HostObject):
        return value.target
    if isinstance(value, JSStringObject):
        # `Server.MapPath(Request.QueryString("p"))`: the item is a String
        # object, and the ASP object model wants the plain string.
        return value.value
    if isinstance(value, (JSFunction, NativeFunction)):
        # A function handed to VBScript has to be callable from there: IIS
        # exposes it as a dispatch with a default member, we use a callable.
        return js_callable(value, rt)
    if getattr(value, "js_typeof_name", None) == "date" or _is_js_date(value):
        # A Date crosses to COM as a date, not as an opaque object.
        from .builtins_date import date_to_python
        return date_to_python(value.ms)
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

    def __js_put__(self, key, value, rt):
        """Assignment straight from JScript: no Variant round trip."""
        self._obj.put(js_to_string(key), value, rt)

    def __js_get__(self, key, rt):
        """Member read straight from JScript: no Variant round trip, so a
        boolean stored from a page reads back as ``true``, not ``-1``."""
        return self._obj.get(js_to_string(key), rt)

    # -- the hooks the VBScript engine calls for host members --------------
    def _member_key(self, name):
        """The JScript property name for a VBScript member reference.

        VBScript hands over the name as the page wrote it (upper-cased by the
        parser), while a JScript object is case-sensitive: IIS resolves the
        name through IDispatch, which is not, so ``o.n`` finds ``n`` and
        ``o.N`` does too.
        """
        name = str(name)
        obj = self._obj
        if name in obj.props:
            return name
        low = name.lower()
        for key in obj.props:
            if key.lower() == low:
                return key
        if isinstance(obj, JSArray) and low == "length":
            return "length"
        if low in ("tostring", "valueof"):
            return low
        return None

    def _vbs_get_prop(self, name):
        key = self._member_key(name)
        if key is None:
            raise AttributeError(name)
        return _vbs_view(self._obj.get(key, self._rt), self._rt, this=self._obj)

    def _vbs_set_prop(self, name, value):
        key = self._member_key(name) or str(name)
        self._obj.put(key, to_js(value, self._rt), self._rt)

    def __getattr__(self, name):
        value = self._obj.get(name, self._rt)
        if value is UNDEFINED:
            raise AttributeError(name)
        return to_py(value, self._rt)

    def __str__(self):
        return js_to_string(self._obj)

    def __vbs_typename__(self):
        return "JScriptTypeInfo"


def _vbs_view(value, rt, this=None):
    """A JScript value as VBScript consumes it.

    Functions become plain Python callables (VBScript calls them like a
    ``Function``), everything else goes through :func:`to_py`.  The owning
    object is passed as ``this`` so ``o.method()`` keeps its receiver.
    """
    if isinstance(value, (JSFunction, NativeFunction)):
        return js_callable(value, rt, this=this)
    return to_py(value, rt)


def js_callable(value, rt, this=None, after=None):
    """Wrap a JScript function so VBScript (or host code) can call it.

    ``after`` runs once the call returns (in a ``finally``), which the ASP host
    uses to re-mirror the JScript globals: a function that assigns a global
    (``function bump() { counter++; }``) must be visible to the VBScript that
    reads that global next.
    """
    receiver = rt.globals if this is None else this

    def call(*args):
        js_args = [to_js(a, rt) for a in args]
        try:
            return to_py(value.call(receiver, js_args), rt)
        finally:
            if after is not None:
                try:
                    after()
                except Exception:
                    pass

    call.__name__ = getattr(value, "name", "") or "jsfunction"
    return call


class JSArrayToVB(VBArray):
    """A JScript array seen from VBScript.

    Indexing, ``UBound`` and ``For Each`` come from VBArray, so the ASP object
    model keeps working; ``arr.length`` - the JScript member a mixed page
    reads - used to be error 438 and is now reported like IIS does.
    """

    def _vbs_get_prop(self, name):
        if str(name).upper() in ("LENGTH", "COUNT"):
            try:
                return self.ubound(1) + 1
            except Exception:
                return 0
        raise AttributeError(name)
