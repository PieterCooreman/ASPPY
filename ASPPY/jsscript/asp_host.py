"""Per-request glue: one JScript runtime wired to the ASP intrinsics.

``AspScriptHost`` is created lazily on first JScript block of a request and
kept on the execution context, so every JScript block in the page (and in its
includes) shares one global scope - which is what IIS does.
"""

from __future__ import annotations

import hashlib
import re
from collections import OrderedDict

from ..ast_nodes import Ident
from ..vb_runtime import VBScriptRuntimeError
from ..vm.values import VBEmpty
from .asp_bridge import (
    HostObject, JScriptError, compilation_error_from_js, error_from_js, js_callable,
    to_js, to_py,
)
from .parser import parse
from .runtime import Runtime
from .values import (
    JSError, JSParseError, JSArray, JSFunction, JSObject, NativeFunction, NULL,
    UNDEFINED, js_to_string,
)

#: Globals injected from the ASP context; never pushed back into VBScript.
_ASP_GLOBALS = (
    "Response", "Request", "Server", "Session", "Application", "Err",
    "ObjectContext", "ASPPY",
)

_PARSE_CACHE_MAX = 256
_parse_cache: "OrderedDict[str, object]" = OrderedDict()


def _cache_key(code, filename):
    digest = hashlib.blake2b(code.encode("utf-8", "replace"), digest_size=12).hexdigest()
    return "%s:%s" % (filename, digest)


def parse_cached(code, filename):
    key = _cache_key(code, filename)
    program = _parse_cache.get(key)
    if program is not None:
        _parse_cache.move_to_end(key)
        return program
    program = parse(code, filename, asp_mode=True)
    _parse_cache[key] = program
    while len(_parse_cache) > _PARSE_CACHE_MAX:
        _parse_cache.popitem(last=False)
    return program


class AspScriptHost:
    """Owns the JScript runtime for one ASP request."""

    def __init__(self, ctx, interp):
        self.ctx = ctx
        self.interp = interp
        self.rt: Runtime = Runtime()
        # ASP's JScript flavour, not plain ECMAScript: code compiled at run time
        # through `new Function(...)` has to accept the same extensions the page
        # itself does (e.g. `Session("k") = v`). See Parser(asp_mode=...).
        self.rt.asp_mode = True
        self._wrappers = {}
        self._published = set()
        self._vb_callables = {}
        self.current_file = ""
        self.rt.host_object = self.host_object
        self.rt.externals = self.lookup_external
        self.rt.asp_create_object = self.create_object
        self.rt.vbarray_values = self._vbarray_values
        self._install_globals()

    def _vbarray_values(self, obj):
        """Read a COM-ish array/collection into plain JScript values."""
        if obj is UNDEFINED or obj is NULL:
            return []
        if isinstance(obj, JSArray):
            return [self._flat(x) for x in obj.to_pylist()]
        target = getattr(obj, "target", None)
        source = target if target is not None else obj
        listed = getattr(obj, "js_host_values", None)
        if listed is not None:
            try:
                values = listed()
            except Exception:
                values = None
            if values is not None:
                return [self._flat(v) for v in values]
        # VB arrays arrive as nested Python lists; JScript arrays may be nested
        # too. A Classic ASP IStringList is a str that iterates as its items,
        # while a plain string is a single value.
        if isinstance(source, str):
            if type(source) is str:
                return [to_js(source, self.rt)]
            return [to_js(v, self.rt) for v in source]
        if isinstance(source, dict):
            return [self._flat(v) for v in source.values()]
        if isinstance(source, (list, tuple)):
            return [self._flat(v) for v in source]
        # A collection with no Items() still walks its keys under For Each, so
        # a VBArray over it gives those names - the same thing IIS reports.
        if hasattr(source, "__iter__"):
            try:
                return [to_js(k, self.rt) for k in source]
            except Exception:
                return []
        return []

    def _flat(self, value):
        if isinstance(value, JSArray):
            return [self._flat(x) for x in value.to_pylist()]
        if isinstance(value, (list, tuple)):
            return [self._flat(x) for x in value]
        return to_js(value, self.rt)

    # -- ASP intrinsics ----------------------------------------------------
    def _install_globals(self):
        rt = self.rt
        pairs = (
            ("Response", getattr(self.ctx, "Response", None)),
            ("Request", getattr(self.ctx, "Request", None)),
            ("Server", getattr(self.ctx, "Server", None)),
            ("Session", getattr(self.ctx, "Session", None)),
            ("Application", getattr(self.ctx, "Application", None)),
            ("Err", getattr(self.ctx, "Err", None)),
        )
        for name, value in pairs:
            if value is not None:
                rt.set_global(name, self.host_object(value))
        self._published.update(name.upper() for name in _ASP_GLOBALS)
        self._published.update(
            n for n in rt.globals.props if not n[:1].islower() or n in ("eval",))

    def host_object(self, value):
        """Return a stable JScript wrapper for a Python/ASP object."""
        key = id(value)
        wrapper = self._wrappers.get(key)
        if wrapper is not None and wrapper.target is value:
            return wrapper
        wrapper = HostObject(value, self.rt)
        self._wrappers[key] = wrapper
        return wrapper

    def create_object(self, progid):
        server = getattr(self.ctx, "Server", None)
        if server is None:
            raise JSError(self.rt.error("Server object is not available"))
        try:
            obj = server.CreateObject(js_to_string(progid))
        except VBScriptRuntimeError as exc:
            # Keep the COM failure (0x800401F3 for an unknown ProgID) so that
            # `catch (e)` sees the number IIS reports.
            raise JSError(self.rt.host_error(exc)) from None
        except Exception:
            raise JSError(self.rt.error(
                "Automation server can't create object: %s" % progid)) from None
        return to_js(obj, self.rt)

    # -- VBScript interop --------------------------------------------------
    def lookup_external(self, name):
        """Resolve a name JScript does not define from the VBScript world."""
        upper = name.upper()
        procs = getattr(self.interp, "_procs", None) or {}
        proc = procs.get(upper)
        if proc is not None:
            return True, self._wrap_vb_proc(upper, proc)
        env = getattr(self.interp, "env", None)
        if env is not None and upper in env:
            # A name the page DECLARED (Dim, or a JScript var already mirrored)
            # is visible even while it still holds Empty - IIS declares page
            # globals at compile time, so reading one is never "undefined".
            return True, to_js(env[upper], self.rt)
        proc = None
        try:
            proc = self.interp._get_proc(upper)
        except Exception:
            proc = None
        if proc is not None:
            return True, self._wrap_vb_proc(upper, proc)
        return False, UNDEFINED

    def _wrap_vb_proc(self, upper, proc):
        wrapper = self._vb_callables.get(upper)
        if wrapper is not None:
            return wrapper
        rt = self.rt

        def invoke(this, args):
            py_args = [to_py(a, rt) for a in args]
            frame = {}
            names = []
            for index, value in enumerate(py_args):
                arg_name = "__ASP_JSARG_%d" % index
                frame[arg_name] = value
                names.append(arg_name)
            self.interp._locals_stack.append(frame)
            try:
                result = proc.invoke(self.interp, [Ident(n) for n in names])
            finally:
                self.interp._locals_stack.pop()
            return to_js(result, rt)

        wrapper = NativeFunction(invoke, rt, upper)
        self._vb_callables[upper] = wrapper
        return wrapper

    def publish_globals(self):
        """Expose JScript globals to VBScript (functions become callables)."""
        env = getattr(self.interp, "env", None)
        if env is None:
            return
        rt = self.rt
        for name, value in list(rt.globals.props.items()):
            if name in _ASP_GLOBALS:
                continue
            if not name.replace("_", "").replace("$", "").isalnum():
                continue
            upper = name.upper()
            if isinstance(value, (JSFunction, NativeFunction)):
                # A function is published once; re-wrapping it on every unit
                # would throw away the callable VBScript already holds.
                if upper not in env:
                    env[upper] = js_callable(value, rt, after=self.publish_globals)
                    self._published.add(upper)
                continue
            # Values are mirrored every time: a block that assigns a global
            # (`var jv = 11`) must be visible to VBScript that runs afterwards,
            # and a hoisted declaration must not hide the later assignment.
            env[upper] = to_py(value, rt)
            self._published.add(upper)

    def _to_vb_value(self, value):
        rt = self.rt
        if isinstance(value, (JSFunction, NativeFunction)):
            return js_callable(value, rt, after=self.publish_globals)
        return to_py(value, rt)

    # -- execution ---------------------------------------------------------
    def prehoist(self, code, filename, start_line=1, line_map=None):
        """Hoist globals of a block that executes later (``<script runat=server>``)."""
        try:
            program = parse_cached(code, filename)
        except JSParseError as exc:
            raise compilation_error_from_js(exc, filename, start_line, code) from None
        self.rt.interp._hoist(program.body, self.rt.global_env)
        try:
            self.publish_globals()
        except Exception:
            pass
        return program

    def run_unit(self, code, filename, start_line=1, program=None, line_map=None):
        """Execute one JScript unit and mirror its globals into VBScript."""
        self.current_file = filename
        if program is None:
            program = parse_cached(code, filename)
        rt = self.rt
        try:
            rt.run(program)
        except JSError as exc:
            raise self._translate(exc, filename, start_line, code, line_map) from None
        except JSParseError as exc:
            raise compilation_error_from_js(exc, filename, start_line, code) from None
        finally:
            try:
                self.publish_globals()
            except Exception:
                pass

    def eval_expression(self, source, filename, start_line=1, line_map=None):
        """Evaluate ``<%= expr %>`` for a JScript page."""
        from . import ast as _ast
        try:
            program = parse_cached(source, filename)
        except JSParseError as exc:
            raise compilation_error_from_js(exc, filename, start_line, source) from None
        rt = self.rt
        try:
            body = program.body
            if len(body) == 1 and isinstance(body[0], _ast.ExprStmt):
                return rt.interp.eval(body[0].expr, rt.global_env)
            rt.run(program)
            return UNDEFINED
        except JSError as exc:
            raise self._translate(exc, filename, start_line, source, line_map) from None

    def _translate(self, exc, filename, start_line, source, line_map=None):
        err = error_from_js(exc, filename, source)
        rel = exc.js_line or 0
        lines = source.splitlines()
        if rel and line_map and 1 <= rel <= len(line_map):
            # Exact page line for the statement that blew up.
            setattr(err, 'asp_start_line', line_map[rel - 1])
        elif rel:
            setattr(err, 'asp_start_line', start_line + rel - 1)
        if rel and 1 <= rel <= len(lines):
            text = lines[rel - 1].strip()
            setattr(err, 'asp_source_block', text)
            # IIS points the caret at the offending token; the runtime only
            # quotes it in the message ("'x' is undefined"), so look it up.
            m = re.search(r"'([^']+)'",
                          str(getattr(err, 'description', '') or str(exc)))
            if m:
                pos = text.find(m.group(1))
                if pos >= 0:
                    setattr(err, 'asp_start_col', pos + 1)
        if not getattr(err, 'asp_start_col', 0):
            setattr(err, 'asp_start_col', 1)
        setattr(err, 'asp_file', filename)
        return err

    # -- helpers used by the runner ---------------------------------------
    def call_js_function(self, fn, args):
        js_args = [to_js(a, self.rt) for a in args]
        result = fn.call(self.rt.globals, js_args)
        return to_py(result, self.rt)


def get_host(ctx, interp):
    """Return (creating if needed) the JScript host for this request."""
    host = getattr(ctx, "JScriptHost", None)
    if host is None:
        host = AspScriptHost(ctx, interp)
        ctx.JScriptHost = host
    else:
        host.interp = interp
    return host
