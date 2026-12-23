"""Per-request JScript runtime: global object, prototypes and error factories."""

from __future__ import annotations

from . import ast
from .interp import Env, Interpreter, _Return
from .values import (
    DONT_ENUM, ArgumentsArray, JSError, JSArray, JSFunction, JSObject, JSRegExp,
    NativeFunction, NULL, UNDEFINED, JSParseError, js_to_string, to_integer,
)

#: HRESULTs JScript uses for its own failures, mirrored from the error name.
#: ``e.number`` is the signed 32-bit view of these, so an undefined variable
#: reads -2146823279 the way IIS reports it.
_ERROR_NUMBERS = {
    "Error": 0x800A139E,
    "ReferenceError": 0x800A1391,
    "TypeError": 0x800A138F,
    "RangeError": 0x800A1393,
    "SyntaxError": 0x800A03EA,
    "URIError": 0x800A1395,
    "EvalError": 0x800A1394,
}


def to_signed(number):
    """Windows error number as the signed integer JScript exposes."""
    number = int(number) & 0xFFFFFFFF
    return number - 0x100000000 if number >= 0x80000000 else number


class Runtime:
    """Holds the global object and prototype objects for one script context.

    One runtime is created per ASP request (not per page), so globals declared
    in ``<%@ LANGUAGE=JScript %>`` blocks, ``<script runat="server">`` blocks
    and included files all share the same global scope - exactly like IIS.
    """

    def __init__(self, filename="<jscript>"):
        self.filename = filename
        self.globals = JSObject(None, "global")
        self.object_prototype = JSObject(None, "Object")
        self.function_prototype = JSObject(self.object_prototype, "Function")
        self.array_prototype = JSObject(self.object_prototype, "Array")
        self.string_prototype = JSObject(self.object_prototype, "String")
        self.number_prototype = JSObject(self.object_prototype, "Number")
        self.boolean_prototype = JSObject(self.object_prototype, "Boolean")
        self.date_prototype = JSObject(self.object_prototype, "Date")
        self.regexp_prototype = JSObject(self.object_prototype, "RegExp")
        self.error_prototype = JSObject(self.object_prototype, "Error")
        self.eval_error_prototype = JSObject(self.error_prototype, "Error")
        self.range_error_prototype = JSObject(self.error_prototype, "Error")
        self.reference_error_prototype = JSObject(self.error_prototype, "Error")
        self.syntax_error_prototype = JSObject(self.error_prototype, "Error")
        self.type_error_prototype = JSObject(self.error_prototype, "Error")
        self.uri_error_prototype = JSObject(self.error_prototype, "Error")

        self.interp = Interpreter(self)
        self.externals = None       # callable(name) -> (found, value)
        self.eval_function = None   # installed by builtins
        self.strict_mode = False
        self.regexp_statics = {}
        self.current_file = filename

        from . import builtins as _builtins
        _builtins.install(self)
        # Every runtime starts with fresh globals; the ASP objects are injected
        # by the bridge once the request context exists.
        self.global_env = Env(parent=None, is_function=True, rt=self)
        self.global_env.vars = self.globals.props
        # At global scope `this` is the global object, as in JScript.
        self.global_env.this_value = self.globals

    # -- errors ------------------------------------------------------------
    def _proto_for(self, name):
        return {
            "Error": self.error_prototype,
            "EvalError": self.eval_error_prototype,
            "RangeError": self.range_error_prototype,
            "ReferenceError": self.reference_error_prototype,
            "SyntaxError": self.syntax_error_prototype,
            "TypeError": self.type_error_prototype,
            "URIError": self.uri_error_prototype,
        }.get(name, self.error_prototype)

    def error_object(self, name, message, number=None):
        obj = JSObject(self._proto_for(name), "Error")
        obj.define("name", name)
        obj.define("message", message if message is not None else "")
        # JScript errors carry the Windows error number and a duplicate of the
        # text in `description`, which legacy code prints and logs.  A caught
        # `'x' is undefined` reads -2146823279 (0x800A1391) on IIS.
        if number is None:
            number = _ERROR_NUMBERS.get(name, _ERROR_NUMBERS["Error"])
        obj.define("number", to_signed(number))
        obj.define("description", message if message is not None else "")
        return obj

    def error(self, message):
        return self.error_object("Error", message)

    def type_error(self, message):
        return self.error_object("TypeError", message)

    def reference_error(self, message):
        return self.error_object("ReferenceError", message)

    def syntax_error(self, message):
        return self.error_object("SyntaxError", message)

    def range_error(self, message):
        return self.error_object("RangeError", message)

    def uri_error(self, message):
        return self.error_object("URIError", message)

    def internal_error(self, message):
        return self.error_object("Error", "Internal JScript error: %s" % message)

    def host_error(self, exc):
        """Turn an ASP/COM failure into a catchable JScript Error object.

        IIS lets JScript catch COM and ASP errors - ``try { Server.CreateObject
        ("No.Such") } catch (e) {}`` - so a host exception must arrive as a
        throwable value, not as a page-level 500.  The Windows error number
        becomes ``e.number`` and the text fills ``message`` and ``description``.
        """
        defn = getattr(exc, "error_def", None)
        number = getattr(defn, "number", None) or getattr(exc, "number", None)
        description = getattr(exc, "description", None) or js_to_string(exc)
        # Errors raised by the object model are plain COM errors, not one of
        # the named JavaScript error classes.
        obj = self.error_object("Error", description)
        if number:
            number = int(number)
            if 0 < number < 0x10000:
                # VBScript/COM errors travel as HRESULT 0x800A0000 + n, so the
                # Dictionary's duplicate key (457) reads -2146827831 in JScript.
                number += 0x800A0000
            obj.define("number", to_signed(number))
        return obj

    # -- helpers -----------------------------------------------------------
    def make_regexp(self, pattern, flags):
        if isinstance(pattern, JSRegExp):
            if not flags:
                return pattern
            return JSRegExp(pattern.pattern, flags, self)
        return JSRegExp(js_to_string(pattern), flags or "", self)

    def typeof(self, value):
        if value is UNDEFINED:
            return "undefined"
        if value is NULL:
            return "object"
        if isinstance(value, bool):
            return "boolean"
        if isinstance(value, (int, float)):
            return "number"
        if isinstance(value, str):
            return "string"
        if isinstance(value, (JSFunction, NativeFunction)):
            return "function"
        # A value with its own JScript type name: a COM date is "date", which
        # is neither "object" nor "number" on IIS.
        type_name = getattr(value, "js_typeof_name", None)
        if type_name is not None:
            return type_name
        if isinstance(value, JSObject):
            return "object"
        # Bridged host objects: expose their own type name.
        type_of = getattr(value, "js_host_typeof", None)
        if type_of is not None:
            return type_of()
        return "object"

    # -- execution ---------------------------------------------------------
    def call_user_function(self, fn, this_value, args):
        env = Env(parent=fn.scope, is_function=True, rt=self)
        env.this_value = this_value
        params = fn.params
        for i, name in enumerate(params):
            env.vars[name] = args[i] if i < len(args) else UNDEFINED
        # arguments[i] and the i-th parameter are the same slot in JScript.
        arguments = ArgumentsArray(self.array_prototype, args, env.vars, params)
        arguments.define("callee", fn, DONT_ENUM)
        arguments.define("length", len(args), DONT_ENUM)
        env.vars["arguments"] = arguments
        if fn.name:
            env.vars[fn.name] = fn
        body = fn.body.body if isinstance(fn.body, ast.Block) else fn.body
        self.interp._hoist(body, env)
        try:
            self.interp.exec_statements(body, env)
        except _Return as ret:
            return ret.value
        return UNDEFINED

    def eval_source(self, source, env=None, filename=None):
        """Run ``source`` and return the value of its last expression.

        That completion value is what ``eval('1+2')`` must produce; statements
        before it still execute in the caller's scope.
        """
        from . import ast as _ast
        from .parser import parse
        env = env or self.global_env
        try:
            program = parse(source, filename or "eval")
        except JSParseError as exc:
            # A syntax error inside eval() is a *catchable* SyntaxError, not a
            # fatal compile failure of the whole unit.
            raise JSError(self.syntax_error(str(exc))) from None
        body = program.body
        if body and isinstance(body[-1], _ast.ExprStmt):
            if len(body) > 1:
                self.run(_ast.Program(body[:-1], 1), env)
            return self.interp.eval(body[-1].expr, env)
        self.interp._hoist(program.body, env)
        try:
            self.interp.exec_statements(program.body, env)
        except _Return as ret:
            return ret.value
        return UNDEFINED

    def run(self, program, env=None):
        env = env or self.global_env
        self.interp._hoist(program.body, env)
        try:
            self.interp.exec_statements(program.body, env)
        except _Return as ret:
            return ret.value
        except JSError as exc:
            # Errors raised from expression evaluation (undefined name, bad
            # property access ...) do not know their line yet; the statement
            # executor does, and the ASP layer needs it for /page.asp, line N.
            if exc.js_line is None:
                exc.js_line = self.interp.current_line
                exc.js_file = self.interp.filename
            raise
        return UNDEFINED

    # -- globals -----------------------------------------------------------
    def set_global(self, name, value):
        self.globals.props[name] = value

    def get_global(self, name):
        return self.globals.get(name, self)

    def has_global(self, name):
        return self.globals.has_own(name)

    # -- JScript Enumerator -------------------------------------------------
    def make_enumerator(self, obj):
        """``new Enumerator(collection)`` - JScript's COM-style iterator."""
        values = []
        if obj is not UNDEFINED and obj is not NULL:
            # A COM collection enumerates its KEYS in Classic ASP.
            keys = getattr(obj, "js_host_keys", None)
            if keys is not None:
                listed = keys()
                if listed:
                    values = list(listed)
            host = getattr(obj, "js_host_values", None)
            if not values and host is not None:
                listed = host()
                if listed is not None:
                    values = list(listed)
            if not values and isinstance(obj, JSObject):
                if isinstance(obj, JSArray):
                    values = obj.to_pylist()
                else:
                    values = [obj.get(k, self) for k in obj.enumerable_keys()]
        return _Enumerator(self, values)


    # -- JScript VBArray ----------------------------------------------------
    def make_vbarray(self, obj):
        """``new VBArray(safeArray)`` - a SAFEARRAY wrapper.

        IIS pages use it to turn COM/VB arrays into something JScript can loop
        over: ``new VBArray(Request.Form("f")).toArray()``. The ASP host
        installs a converter that knows how to read its own collections; plain
        scripts only ever pass JScript arrays.
        """
        convert = getattr(self, "vbarray_values", None)
        if convert is not None:
            data = convert(obj)
        else:
            data = self._plain_values(obj)
        return _VBArray(self, data or [])

    def _plain_values(self, obj):
        if obj is UNDEFINED or obj is NULL:
            return []
        if isinstance(obj, JSArray):
            return [_plain_item(x) for x in obj.to_pylist()]
        host = getattr(obj, "js_host_values", None)
        if host is not None:
            listed = host()
            if listed is not None:
                return [_plain_item(x) for x in listed]
        if isinstance(obj, (list, tuple)):
            return [_plain_item(x) for x in obj]
        return []


def _plain_item(value):
    """JSArray -> nested Python list, so a 2-D VBArray keeps its shape."""
    if isinstance(value, JSArray):
        return [_plain_item(x) for x in value.to_pylist()]
    return value


class _VBArray(JSObject):
    """A read-only, optionally multi-dimensional array as JScript sees it."""

    __slots__ = ("rt", "data")

    def __init__(self, rt, data):
        super().__init__(rt.object_prototype, "VBArray")
        self.rt = rt
        self.data = data
        self._install(rt)

    def _dim_length(self, dim):
        node = self.data
        depth = 1
        while isinstance(node, list):
            if depth == dim:
                return len(node)
            if not node:
                return 0
            node = node[0]
            depth += 1
        return 0 if dim > 1 else len(self.data)

    def _install(self, rt):
        def dimensions(this, args):
            depth = 1
            node = self.data
            while isinstance(node, list) and node and isinstance(node[0], list):
                node = node[0]
                depth += 1
            return depth

        def lbound(this, args):
            return 0

        def ubound(this, args):
            dim = to_integer(args[0]) if args else 1
            if dim < 1:
                raise JSError(rt.error_object("Error", "Subscript out of range"))
            return self._dim_length(dim) - 1

        def get_item(this, args):
            node = self.data
            for raw in args:
                index = to_integer(raw)
                if not isinstance(node, list) or not (0 <= index < len(node)):
                    raise JSError(rt.error_object("Error", "Subscript out of range"))
                node = node[index]
            return node

        def to_array(this, args):
            def convert(node):
                if isinstance(node, list):
                    return JSArray(rt.array_prototype, [convert(x) for x in node])
                return node
            return convert(self.data)

        for name, fn in (("dimensions", dimensions), ("lbound", lbound),
                         ("ubound", ubound), ("getItem", get_item),
                         ("toArray", to_array)):
            self.define(name, NativeFunction(fn, rt, name), DONT_ENUM)


class _Enumerator(JSObject):
    __slots__ = ("rt", "values", "index")

    def __init__(self, rt, values):
        super().__init__(rt.object_prototype, "Enumerator")
        self.rt = rt
        self.values = values
        self.index = 0
        proto = self

        def _at_end(this, args):
            return self.index >= len(self.values)

        def _item(this, args):
            if 0 <= self.index < len(self.values):
                return self.values[self.index]
            return UNDEFINED

        def _move_first(this, args):
            self.index = 0
            return UNDEFINED

        def _move_next(this, args):
            if self.index < len(self.values):
                self.index += 1
            return UNDEFINED

        for name, fn in (("atEnd", _at_end), ("item", _item),
                         ("moveFirst", _move_first), ("moveNext", _move_next)):
            self.define(name, NativeFunction(fn, rt, name), DONT_ENUM)

