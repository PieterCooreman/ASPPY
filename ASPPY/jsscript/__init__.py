"""JScript engine for ASPPY.

A pure-Python implementation of the script language that Classic ASP pages use
on IIS: ECMAScript 3 plus the ES5 and Microsoft-specific parts (``JSON``,
``Enumerator``, ``ScriptEngine``, ``ActiveXObject``) that Windows-era pages
depend on.  It is wired into the ASP pipeline by
:mod:`ASPPY.jsscript.asp_bridge`, which lets one page mix VBScript and JScript
blocks that share ``Request``, ``Response``, ``Session``, ``Application``,
``Server`` and each other's functions.

Public API::

    from ASPPY.jsscript import Runtime, run_source

    rt = Runtime()
    run_source(rt, 'Response.Write("hello")')
"""

from __future__ import annotations

from .interp import Interpreter, MAX_JS_DEPTH
from .parser import parse, parse_expression
from .runtime import Runtime
from .values import (
    JSError, JSParseError, JSArray, JSFunction, JSObject, JSRegExp,
    NativeFunction, NULL, UNDEFINED, js_to_string,
)

__all__ = [
    "Runtime", "Interpreter", "parse", "parse_expression", "run_source",
    "eval_source", "JSError", "JSParseError", "JSObject", "JSArray",
    "JSFunction", "NativeFunction", "JSRegExp", "NULL", "UNDEFINED",
    "js_to_string", "MAX_JS_DEPTH",
]


def run_source(rt: Runtime, source: str, filename: str = "<jscript>"):
    """Parse and execute ``source`` in the runtime's global scope."""
    program = parse(source, filename)
    return rt.run(program)


def eval_source(rt: Runtime, source: str, filename: str = "<jscript>"):
    """Evaluate ``source`` as an expression and return its value."""
    expr = parse_expression(source, filename)
    return rt.interp.eval(expr, rt.global_env)


def run_capture(rt: Runtime, source: str, filename: str = "<jscript>"):
    """Execute a program and return the value of its last expression.

    This is what a REPL, ``asppy-render --eval`` and the test-suite use; ASP
    pages themselves only need :func:`run_source`.
    """
    from . import ast as _ast
    program = parse(source, filename)
    body = program.body
    if body and isinstance(body[-1], _ast.ExprStmt):
        if len(body) > 1:
            rt.run(_ast.Program(body[:-1], 1))
        return rt.interp.eval(body[-1].expr, rt.global_env)
    return rt.run(program)
