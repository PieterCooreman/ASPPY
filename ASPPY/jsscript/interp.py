"""The JScript evaluator.

An AST-walking interpreter with real ECMAScript semantics for the parts that
Classic ASP pages depend on: function-scoped ``var`` hoisting, closures,
``this`` binding, ``try``/``catch``/``finally`` completions, labelled
``break``/``continue``, ``with``, ``delete``/``typeof``/``instanceof``/``in``,
prototype chains, and the full set of coercions (``ToNumber``, ``ToString``,
``ToPrimitive``, abstract ``==``).
"""

from __future__ import annotations

import math

from ..vb_errors import VBScriptError
from ..vb_runtime import VBScriptRuntimeError
from . import ast
from .values import (
    DONT_ENUM, JSError, JSArray, JSFunction, JSObject, JSRegExp, NativeFunction,
    NULL, UNDEFINED, js_to_string, number_to_string, string_to_number,
    to_boolean, to_int32, to_integer, to_number, to_object, to_primitive,
    to_string, to_uint32, JSStringObject,
)

MAX_JS_DEPTH = 900


# -- completions -----------------------------------------------------------
class _Break(Exception):
    def __init__(self, label=None):
        self.label = label


class _Continue(Exception):
    def __init__(self, label=None):
        self.label = label


class _Return(Exception):
    def __init__(self, value):
        self.value = value


def _skips_finally(exc) -> bool:
    """True for the exceptions that abort the page instead of failing it.

    ``Response.End()`` (and a transfer) unwinds the script, and IIS does not
    run ``finally`` blocks on the way out - the page is over, the response is
    already flushed.  The marker attribute keeps this module from importing the
    ASP object model just to name the exception.
    """
    return exc is not None and getattr(type(exc), "_asp_page_abort", False)


# -- scopes ----------------------------------------------------------------
def _obj_has(obj, name):
    """Is ``name`` reachable on a ``with`` object (own, inherited or hosted)?"""
    if obj is None:
        return False
    if isinstance(obj, JSObject):
        cur = obj
        while cur is not None:
            if cur.has_own(name):
                return True
            if cur._host is not None:
                try:
                    if cur._host.js_host_get(name, cur.rt)[0]:
                        return True
                except Exception:
                    pass
            cur = cur.proto
        return False
    return hasattr(obj, str(name))


class Env:
    """A scope: a dict of bindings, a parent link, optional ``with`` object."""

    __slots__ = ("vars", "parent", "obj", "is_function", "this_value", "rt",
                 "func_scope", "global_obj")

    def __init__(self, parent=None, obj=None, is_function=False, rt=None):
        self.vars = {}
        self.parent = parent
        self.obj = obj
        self.is_function = is_function
        self.this_value = UNDEFINED
        self.rt = rt or (parent.rt if parent is not None else None)
        if is_function or parent is None:
            self.func_scope = self
        else:
            self.func_scope = parent.func_scope

    # -- lookup ------------------------------------------------------------
    def find(self, name):
        """Return (env, value) for the binding, or (None, UNDEFINED)."""
        env = self
        while env is not None:
            if env.obj is not None and _obj_has(env.obj, name):
                return env, env.obj.get(name, env.rt)
            if name in env.vars:
                return env, env.vars[name]
            if env.parent is None:
                return None, UNDEFINED
            env = env.parent
        return None, UNDEFINED

    def get(self, name):
        found, value = self.find(name)
        if found is None:
            externals = getattr(self.rt, "externals", None) if self.rt else None
            if externals is not None:
                found_external, value = externals(name)
                if found_external:
                    return value
            raise JSError(self.rt.reference_error("'%s' is undefined" % name))
        return value

    def get_or_none(self, name):
        """Look up without throwing for undeclared names (used by typeof)."""
        found, value = self.find(name)
        if found is not None:
            return True, value
        externals = getattr(self.rt, "externals", None) if self.rt else None
        if externals is not None:
            return externals(name)
        return False, UNDEFINED

    def set(self, name, value):
        """Assign, creating a global property when the name is undeclared."""
        env = self
        while env is not None:
            if env.obj is not None and _obj_has(env.obj, name):
                env.obj.put(name, value, env.rt)
                return
            if name in env.vars:
                env.vars[name] = value
                return
            if env.parent is None:
                break
            env = env.parent
        root = self
        while root.parent is not None:
            root = root.parent
        if getattr(root.rt, "strict_mode", False):
            raise JSError(self.rt.reference_error("'%s' is undefined" % name))
        root.rt.globals.put(name, value, root.rt)

    def declare_var(self, name, value=UNDEFINED):
        """Declare in the nearest function scope (``var`` hoisting)."""
        scope = self.func_scope
        if name not in scope.vars:
            scope.vars[name] = value
        return scope

    def this_value_for(self):
        env = self
        while env is not None:
            if env.is_function:
                return env.this_value
            if env.parent is None:
                return env.rt.globals
            env = env.parent
        return self.rt.globals


class Interpreter:
    """Evaluates JScript ASTs against a :class:`~ASPPY.jsscript.runtime.Runtime`."""

    def __init__(self, rt):
        self.rt = rt
        self.depth = 0
        self.filename = "<jscript>"
        self.current_line = 0
        # Active call stack of function objects, innermost last. JScript exposes
        # `arguments.callee.caller` and legacy ASP relies on it (the MAE
        # framework decides how to buffer a template by comparing
        # `arguments.callee.caller` against `M.display`).
        self.call_stack = []
        self._stmt_handlers = {
            ast.Block: self._st_block,
            ast.VarDecl: self._st_var,
            ast.FuncDecl: self._st_funcdecl,
            ast.ExprStmt: self._st_expr,
            ast.If: self._st_if,
            ast.For: self._st_for,
            ast.ForIn: self._st_forin,
            ast.While: self._st_while,
            ast.DoWhile: self._st_dowhile,
            ast.Switch: self._st_switch,
            ast.Break: self._st_break,
            ast.Continue: self._st_continue,
            ast.Return: self._st_return,
            ast.Throw: self._st_throw,
            ast.Try: self._st_try,
            ast.With: self._st_with,
            ast.Label: self._st_label,
            ast.Empty: self._st_empty,
            ast.Debugger: self._st_empty,
            ast.Program: self._st_block,
        }
        self._expr_handlers = {
            ast.Num: self._ev_num,
            ast.Str: self._ev_str,
            ast.Bool: self._ev_bool,
            ast.NullLit: self._ev_null,
            ast.RegexLit: self._ev_regex,
            ast.Ident: self._ev_ident,
            ast.This: self._ev_this,
            ast.ArrayLit: self._ev_array,
            ast.ObjectLit: self._ev_object,
            ast.FuncExpr: self._ev_func,
            ast.Member: self._ev_member,
            ast.Call: self._ev_call,
            ast.New: self._ev_new,
            ast.Unary: self._ev_unary,
            ast.Update: self._ev_update,
            ast.Binary: self._ev_binary,
            ast.Logical: self._ev_logical,
            ast.Cond: self._ev_cond,
            ast.Assign: self._ev_assign,
            ast.Seq: self._ev_seq,
        }

    # -- program -----------------------------------------------------------
    def run(self, program: ast.Program, env: Env):
        self.exec_statements(program.body, env)

    def exec_statements(self, stmts, env):
        handler_map = self._stmt_handlers
        for stmt in stmts:
            handler = handler_map.get(type(stmt))
            if handler is None:
                raise JSError(self.rt.internal_error("Unknown statement %r" % (stmt,)))
            self.current_line = stmt.line
            handler(stmt, env, ())

    # Backwards-compatible single-statement entry point (used by the ASP runner).
    def exec_stmt(self, stmt, env, labels=()):
        handler = self._stmt_handlers.get(type(stmt))
        if handler is None:
            raise JSError(self.rt.internal_error("Unknown statement %r" % (stmt,)))
        self.current_line = stmt.line
        handler(stmt, env, labels)

    # -- statements --------------------------------------------------------
    def _st_block(self, stmt, env, labels):
        self.exec_statements(stmt.body, env)

    def _st_empty(self, stmt, env, labels):
        pass

    def _st_var(self, stmt, env, labels):
        for name, init in stmt.decls:
            scope = env.declare_var(name)
            if init is not None:
                value = self.eval(init, env)
                # `var x = 1` inside a `with` block still targets the variable,
                # not the object member, so assign on the declaring scope.
                if name in scope.vars:
                    scope.vars[name] = value
                else:
                    scope.vars[name] = value

    def _st_funcdecl(self, stmt, env, labels):
        # Hoisted already; executing the declaration is a no-op.
        pass

    def _st_expr(self, stmt, env, labels):
        self.eval(stmt.expr, env)

    def _st_if(self, stmt, env, labels):
        if to_boolean(self.eval(stmt.test, env)):
            self.exec_stmt(stmt.cons, env)
        elif stmt.alt is not None:
            self.exec_stmt(stmt.alt, env)

    def _st_while(self, stmt, env, labels):
        while to_boolean(self.eval(stmt.test, env)):
            try:
                self.exec_stmt(stmt.body, env)
            except _Break as exc:
                if exc.label is None or exc.label in labels:
                    break
                raise
            except _Continue as exc:
                if exc.label is None or exc.label in labels:
                    continue
                raise

    def _st_dowhile(self, stmt, env, labels):
        while True:
            try:
                self.exec_stmt(stmt.body, env)
            except _Break as exc:
                if exc.label is None or exc.label in labels:
                    break
                raise
            except _Continue as exc:
                if not (exc.label is None or exc.label in labels):
                    raise
            if not to_boolean(self.eval(stmt.test, env)):
                break

    def _st_for(self, stmt, env, labels):
        if stmt.init is not None:
            if isinstance(stmt.init, ast.VarDecl):
                self._st_var(stmt.init, env, labels)
            else:
                self.exec_stmt(stmt.init, env)
        while True:
            if stmt.test is not None and not to_boolean(self.eval(stmt.test, env)):
                break
            try:
                self.exec_stmt(stmt.body, env)
            except _Break as exc:
                if exc.label is None or exc.label in labels:
                    break
                raise
            except _Continue as exc:
                if not (exc.label is None or exc.label in labels):
                    raise
            if stmt.update is not None:
                self.eval(stmt.update, env)

    def _st_forin(self, stmt, env, labels):
        obj = self.eval(stmt.obj, env)
        if obj is UNDEFINED or obj is NULL:
            return
        boxed = to_object(obj, self.rt)
        if stmt.each:
            keys = self._each_keys(boxed)
        else:
            keys = boxed.enumerable_keys()
        for key in keys:
            value = key if stmt.each else key
            if not stmt.each:
                value = key
            if stmt.declare and isinstance(stmt.target, ast.Ident):
                env.declare_var(stmt.target.name)
                env.set(stmt.target.name, value)
            else:
                self._assign_to(stmt.target, value, env)
            try:
                self.exec_stmt(stmt.body, env)
            except _Break as exc:
                if exc.label is None or exc.label in labels:
                    break
                raise
            except _Continue as exc:
                if not (exc.label is None or exc.label in labels):
                    raise

    def _each_keys(self, boxed):
        """JScript's ``for each (x in coll)`` yields values, not keys."""
        keys = []
        if isinstance(boxed, JSArray):
            return boxed.to_pylist()
        if hasattr(boxed, "js_host_values"):
            values = boxed.js_host_values()
            if values is not None:
                return values
        # Plain objects: iterate values (JScript walks the enumerator).
        return [boxed.get(k, self.rt) for k in boxed.enumerable_keys()]

    def _st_switch(self, stmt, env, labels):
        disc = self.eval(stmt.disc, env)
        matched = False
        try:
            for case in stmt.cases:
                if not matched:
                    if case.test is None:
                        matched = True
                    elif self.strict_equals(disc, self.eval(case.test, env)):
                        matched = True
                if matched:
                    for sub in case.body:
                        self.exec_stmt(sub, env)
        except _Break as exc:
            if exc.label is None or exc.label in labels:
                return
            raise

    def _st_break(self, stmt, env, labels):
        raise _Break(stmt.label)

    def _st_continue(self, stmt, env, labels):
        raise _Continue(stmt.label)

    def _st_return(self, stmt, env, labels):
        value = UNDEFINED if stmt.expr is None else self.eval(stmt.expr, env)
        raise _Return(value)

    def _st_throw(self, stmt, env, labels):
        value = self.eval(stmt.expr, env)
        err = JSError(value, js_line=stmt.line)
        raise err

    def _st_try(self, stmt, env, labels):
        pending = None
        try:
            try:
                self.exec_stmt(stmt.block, env)
            except (JSError, VBScriptError) as exc:
                if stmt.catch_body is None:
                    raise
                if isinstance(exc, JSError):
                    caught = exc.value
                else:
                    # 桥接组件（ADODB/FSO 等）抛出的 VBScript 错误，包装成带
                    # description/message 的 JS 错误对象，供 catch(e) 读取
                    caught = JSObject(self.rt.object_prototype)
                    desc = str(getattr(exc, "description", exc) or "")
                    caught.props["description"] = desc
                    caught.props["message"] = desc
                catch_env = Env(env, rt=self.rt)
                catch_env.vars[stmt.catch_param] = caught
                self._hoist(stmt.catch_body.body, catch_env)
                self.exec_stmt(stmt.catch_body, catch_env)
        except BaseException as exc:      # includes control-flow completions
            pending = exc
        if stmt.finally_body is not None and not _skips_finally(pending):
            try:
                self.exec_stmt(stmt.finally_body, env)
            except BaseException as exc:
                raise exc from None
        if pending is not None:
            raise pending

    def _st_with(self, stmt, env, labels):
        obj = to_object(self.eval(stmt.obj, env), self.rt)
        inner = Env(env, obj=obj, rt=self.rt)
        self.exec_stmt(stmt.body, inner)

    def _st_label(self, stmt, env, labels):
        try:
            self.exec_stmt(stmt.stmt, env, labels + (stmt.name,))
        except _Break as exc:
            if exc.label == stmt.name:
                return
            raise

    # -- declarations ------------------------------------------------------
    def _hoist(self, stmts, env):
        """Hoist ``var`` names and function declarations into ``env``."""
        var_names = []
        funcs = []
        self._collect_decls(stmts, var_names, funcs)
        scope = env.func_scope
        for name in var_names:
            if name not in scope.vars:
                scope.vars[name] = UNDEFINED
        for decl in funcs:
            fn = JSFunction(decl.params, decl.body, env, self.rt, decl.name,
                            decl.source)
            scope.vars[decl.name] = fn

    def _collect_decls(self, stmts, var_names, funcs):
        for stmt in stmts:
            t = type(stmt)
            if t is ast.VarDecl:
                for name, _init in stmt.decls:
                    var_names.append(name)
            elif t is ast.FuncDecl:
                funcs.append(stmt)
                var_names.append(stmt.name)
            elif t is ast.Block or t is ast.Program:
                self._collect_decls(stmt.body, var_names, funcs)
            elif t is ast.If:
                self._collect_decls([stmt.cons], var_names, funcs)
                if stmt.alt is not None:
                    self._collect_decls([stmt.alt], var_names, funcs)
            elif t is ast.For:
                if isinstance(stmt.init, ast.VarDecl):
                    self._collect_decls([stmt.init], var_names, funcs)
                self._collect_decls([stmt.body], var_names, funcs)
            elif t is ast.ForIn:
                if stmt.declare and isinstance(stmt.target, ast.Ident):
                    var_names.append(stmt.target.name)
                self._collect_decls([stmt.body], var_names, funcs)
            elif t is ast.While or t is ast.DoWhile:
                self._collect_decls([stmt.body], var_names, funcs)
            elif t is ast.Switch:
                for case in stmt.cases:
                    self._collect_decls(case.body, var_names, funcs)
            elif t is ast.Try:
                self._collect_decls(stmt.block.body, var_names, funcs)
                if stmt.catch_body is not None:
                    self._collect_decls(stmt.catch_body.body, var_names, funcs)
                if stmt.finally_body is not None:
                    self._collect_decls(stmt.finally_body.body, var_names, funcs)
            elif t is ast.With:
                self._collect_decls([stmt.body], var_names, funcs)
            elif t is ast.Label:
                self._collect_decls([stmt.stmt], var_names, funcs)

    # -- expressions -------------------------------------------------------
    def eval(self, node, env):
        handler = self._expr_handlers.get(type(node))
        if handler is None:
            raise JSError(self.rt.internal_error("Unknown expression %r" % (node,)))
        return handler(node, env)

    def _ev_num(self, node, env):
        return node.value

    def _ev_str(self, node, env):
        return node.value

    def _ev_bool(self, node, env):
        return node.value

    def _ev_null(self, node, env):
        return NULL

    def _ev_regex(self, node, env):
        return self.rt.make_regexp(node.pattern, node.flags)

    def _ev_ident(self, node, env):
        return env.get(node.name)

    def _ev_this(self, node, env):
        return env.this_value_for()

    def _ev_array(self, node, env):
        arr = JSArray(self.rt.array_prototype)
        for item in node.items:
            if item is None:
                arr.items.append(UNDEFINED)
            else:
                arr.items.append(self.eval(item, env))
        return arr

    def _ev_object(self, node, env):
        obj = JSObject(self.rt.object_prototype)
        for key, value_expr in node.props:
            obj.props[key] = self.eval(value_expr, env)
        return obj

    def _ev_func(self, node, env):
        fn = JSFunction(node.params, node.body, env, self.rt, node.name, node.source)
        proto = JSObject(self.rt.object_prototype)
        proto.define("constructor", fn, DONT_ENUM)
        fn.define("prototype", proto)
        fn.define("length", len(node.params), DONT_ENUM)
        fn.define("name", node.name, DONT_ENUM)
        return fn

    def _member_key(self, node, env):
        if node.computed:
            return js_to_string(self.eval(node.name, env))
        return node.name

    def _ev_member(self, node, env):
        obj = self.eval(node.obj, env)
        key = self._member_key(node, env)
        return self.get_property(obj, key)

    def _caller_of(self, fn):
        """``fn.caller`` as JScript reports it: whoever called ``fn`` right now.

        JScript (unlike ECMAScript) exposes the caller both as
        ``Function.prototype.caller`` and through ``arguments.callee.caller``.
        The answer is only meaningful while ``fn`` is still executing, so the
        active call stack decides; anything else reads as ``null``.
        """
        stack = self.call_stack
        if len(stack) >= 2 and stack[-1] is fn:
            return stack[-2]
        return NULL

    def get_property(self, obj, key):
        if obj is UNDEFINED:
            raise JSError(self.rt.type_error(
                "'undefined' is null or not an object"))
        if obj is NULL:
            raise JSError(self.rt.type_error("'null' is null or not an object"))
        if key == "caller" and isinstance(obj, (JSFunction, NativeFunction)):
            return self._caller_of(obj)
        if isinstance(obj, JSObject):
            return obj.get(key, self.rt)
        if isinstance(obj, str):
            if key == "length":
                return len(obj)
            from .values import array_index
            idx = array_index(key)
            if idx is not None:
                return obj[idx] if idx < len(obj) else UNDEFINED
            return self.rt.string_prototype.get(key, self.rt)
        if isinstance(obj, bool):
            return self.rt.boolean_prototype.get(key, self.rt)
        if isinstance(obj, (int, float)):
            return self.rt.number_prototype.get(key, self.rt)
        # Bridged Python value (ASP object wrapper) that is not a JSObject.
        getter = getattr(obj, "js_host_get", None)
        if getter is not None:
            found, value = getter(key, self.rt)
            return value if found else UNDEFINED
        return UNDEFINED

    def put_property(self, obj, key, value):
        if obj is UNDEFINED or obj is NULL:
            raise JSError(self.rt.type_error(
                "'%s' is null or not an object" % js_to_string(obj)))
        if isinstance(obj, JSObject):
            obj.put(key, value, self.rt)
            return
        if isinstance(obj, (str, int, float, bool)):
            return  # primitives are read-only
        setter = getattr(obj, "js_host_put", None)
        if setter is not None and setter(key, value, self.rt):
            return

    def _ev_call(self, node, env):
        callee_node = node.callee
        this_value = UNDEFINED
        if isinstance(callee_node, ast.Member):
            base = self.eval(callee_node.obj, env)
            key = self._member_key(callee_node, env)
            fn = self.get_property(base, key)
            this_value = base
        elif isinstance(callee_node, ast.Ident):
            name = callee_node.name
            found, fn = env.get_or_none(name)
            if not found:
                raise JSError(self.rt.reference_error("'%s' is undefined" % name))
            this_value = env.this_value_for()
        else:
            fn = self.eval(callee_node, env)
            this_value = env.this_value_for()

        args = [self.eval(a, env) for a in node.args]
        if not isinstance(fn, (JSFunction, NativeFunction)):
            if hasattr(fn, "js_host_call"):
                return fn.js_host_call(this_value, args, self.rt)
            raise JSError(self.rt.type_error(
                "'%s' is not a function" % self._callee_name(callee_node)))
        # Direct `eval(...)` runs in the caller's scope, like JScript.
        if isinstance(callee_node, ast.Ident) and callee_node.name == "eval" \
                and fn is self.rt.eval_function:
            return self.rt.eval_source(js_to_string(args[0]) if args else "",
                                       env, filename="eval")
        return self._invoke(fn, this_value, args, node.line)

    def _callee_name(self, callee_node):
        if isinstance(callee_node, ast.Ident):
            return callee_node.name
        if isinstance(callee_node, ast.Member):
            return callee_node.name if not callee_node.computed else "expression"
        return "expression"

    def _invoke(self, fn, this_value, args, line=0):
        self.depth += 1
        if self.depth > MAX_JS_DEPTH:
            self.depth -= 1
            raise JSError(self.rt.error_object(
                "RangeError", "Out of stack space"))
        saved_line = self.current_line
        self.current_line = line or self.current_line
        self.call_stack.append(fn)
        try:
            return fn.call(this_value, args)
        except JSError as exc:
            if exc.js_line is None:
                exc.js_line = self.current_line
                exc.js_file = self.filename
            raise
        except RecursionError:
            # A page can recurse deeper than CPython's stack allows; report it
            # the way JScript does instead of leaking a Python traceback.
            raise JSError(self.rt.error_object(
                "RangeError", "Out of stack space")) from None
        except (VBScriptError, VBScriptRuntimeError) as exc:
            # An ASP/COM failure (`Server.CreateObject("No.Such")`, a missing
            # file, a duplicate Dictionary key) is catchable from JScript.
            raise JSError(self.rt.host_error(exc),
                          js_line=self.current_line,
                          js_file=self.filename) from None
        finally:
            self.call_stack.pop()
            self.current_line = saved_line
            self.depth -= 1

    def _ev_new(self, node, env):
        ctor = self.eval(node.callee, env)
        args = [self.eval(a, env) for a in node.args]
        if isinstance(ctor, (JSFunction, NativeFunction)):
            self.depth += 1
            if self.depth > MAX_JS_DEPTH:
                self.depth -= 1
                raise JSError(self.rt.error_object("RangeError", "Out of stack space"))
            try:
                return ctor.construct(args)
            except (VBScriptError, VBScriptRuntimeError) as exc:
                # `new ActiveXObject("No.Such")` must be catchable as well.
                raise JSError(self.rt.host_error(exc),
                              js_line=node.line,
                              js_file=self.filename) from None
            finally:
                self.depth -= 1
        if hasattr(ctor, "js_host_construct"):
            try:
                return ctor.js_host_construct(args, self.rt)
            except (VBScriptError, VBScriptRuntimeError) as exc:
                raise JSError(self.rt.host_error(exc),
                              js_line=node.line,
                              js_file=self.filename) from None
        raise JSError(self.rt.type_error(
            "'%s' is not a constructor" % self._callee_name(node.callee)))

    def _ev_unary(self, node, env):
        op = node.op
        if op == "typeof":
            if isinstance(node.expr, ast.Ident):
                found, value = env.get_or_none(node.expr.name)
                if not found:
                    return "undefined"
                return self.rt.typeof(value)
            return self.rt.typeof(self.eval(node.expr, env))
        if op == "delete":
            return self._delete(node.expr, env)
        value = self.eval(node.expr, env)
        if op == "!":
            return not to_boolean(value)
        if op == "-":
            n = to_number(value)
            if n == 0:
                # -0 is a distinct value: 1 / -0 is -Infinity, not Infinity.
                return -0.0
            return -n
        if op == "+":
            return to_number(value)
        if op == "~":
            return ~to_int32(value) if to_int32(value) != -1 else 0
        if op == "void":
            return UNDEFINED
        raise JSError(self.rt.internal_error("Unsupported unary operator %s" % op))

    def _delete(self, node, env):
        if isinstance(node, ast.Member):
            base = self.eval(node.obj, env)
            key = self._member_key(node, env)
            if isinstance(base, JSObject):
                return base.delete(key, self.rt)
            return True
        if isinstance(node, ast.Ident):
            found, _ = env.find(node.name)
            if found is None:
                return True
            env.vars.pop(node.name, None)
            return True
        self.eval(node, env)
        return True

    def _ev_update(self, node, env):
        old = to_number(self.eval(node.target, env))
        new = old + 1 if node.op == "++" else old - 1
        if isinstance(new, float) and new.is_integer() and abs(new) < 2 ** 53:
            new = int(new)
        self._assign_to(node.target, new, env)
        return new if node.prefix else old

    def _ev_binary(self, node, env):
        op = node.op
        left = self.eval(node.left, env)
        right = self.eval(node.right, env)
        return self.binary_op(op, left, right)

    def binary_op(self, op, left, right):
        if op == "+":
            lp = to_primitive(left)
            rp = to_primitive(right)
            if isinstance(lp, str) or isinstance(rp, str):
                return js_to_string(lp) + js_to_string(rp)
            a, b = to_number(lp), to_number(rp)
            result = a + b
            if isinstance(result, float) and result.is_integer() and abs(result) < 2 ** 53:
                return int(result)
            return result
        if op == "-":
            return self._norm(to_number(left) - to_number(right))
        if op == "*":
            result = to_number(left) * to_number(right)
            return self._norm(result)
        if op == "/":
            a, b = to_number(left), to_number(right)
            if b == 0:
                if a == 0 or (isinstance(a, float) and math.isnan(a)):
                    return float("nan")
                neg = (a < 0) != (str(b).startswith("-"))
                return float("-inf") if neg else float("inf")
            return self._norm(a / b)
        if op == "%":
            a, b = to_number(left), to_number(right)
            if b == 0 or (isinstance(a, float) and math.isnan(a)) or \
                    (isinstance(b, float) and math.isnan(b)):
                return float("nan")
            if isinstance(a, int) and isinstance(b, int):
                r = abs(a) % abs(b)
                return -r if a < 0 else r
            return self._norm(math.fmod(a, b))
        if op == "<<":
            return to_int32(to_int32(left) << (to_uint32(right) & 31))
        if op == ">>":
            return to_int32(left) >> (to_uint32(right) & 31)
        if op == ">>>":
            return to_uint32(left) >> (to_uint32(right) & 31)
        if op == "&":
            return to_int32(left) & to_int32(right)
        if op == "|":
            return to_int32(left) | to_int32(right)
        if op == "^":
            return to_int32(left) ^ to_int32(right)
        if op == "<":
            return self.less_than(left, right)
        if op == ">":
            return self.less_than(right, left)
        if op == "<=":
            return not self.less_than(right, left)
        if op == ">=":
            return not self.less_than(left, right)
        if op == "==":
            return self.abstract_equals(left, right)
        if op == "!=":
            return not self.abstract_equals(left, right)
        if op == "===":
            return self.strict_equals(left, right)
        if op == "!==":
            return not self.strict_equals(left, right)
        if op == "instanceof":
            return self.instance_of(left, right)
        if op == "in":
            return self.has_property(to_object(right, self.rt), js_to_string(left))
        raise JSError(self.rt.internal_error("Unsupported operator %s" % op))

    @staticmethod
    def _norm(value):
        if isinstance(value, float) and value.is_integer() and abs(value) < 2 ** 53:
            return int(value)
        return value

    def less_than(self, left, right):
        lp = to_primitive(left, "number")
        rp = to_primitive(right, "number")
        if isinstance(lp, str) and isinstance(rp, str):
            return lp < rp
        a, b = to_number(lp), to_number(rp)
        if isinstance(a, float) and math.isnan(a):
            return False
        if isinstance(b, float) and math.isnan(b):
            return False
        return a < b

    def strict_equals(self, a, b):
        if a is UNDEFINED or b is UNDEFINED:
            return a is b
        if a is NULL or b is NULL:
            return a is b
        if isinstance(a, bool) or isinstance(b, bool):
            return isinstance(a, bool) and isinstance(b, bool) and a == b
        if isinstance(a, (int, float)) and isinstance(b, (int, float)):
            if isinstance(a, float) and math.isnan(a):
                return False
            if isinstance(b, float) and math.isnan(b):
                return False
            return a == b
        if isinstance(a, str) and isinstance(b, str):
            return a == b
        return a is b

    def abstract_equals(self, a, b):
        # null/undefined only ever equal each other (ES3 11.9.3, 1-2). This has
        # to be decided before the type-group shortcut, which deliberately
        # groups neither of them.
        if a is NULL or a is UNDEFINED or b is NULL or b is UNDEFINED:
            return ((a is NULL or a is UNDEFINED)
                    and (b is NULL or b is UNDEFINED))
        if self._same_type_group(a, b):
            return self.strict_equals(a, b)
        if isinstance(a, (int, float)) and isinstance(b, str):
            return self.abstract_equals(a, to_number(b))
        if isinstance(a, str) and isinstance(b, (int, float)):
            return self.abstract_equals(to_number(a), b)
        if isinstance(a, bool):
            return self.abstract_equals(1 if a else 0, b)
        if isinstance(b, bool):
            return self.abstract_equals(a, 1 if b else 0)
        if isinstance(a, JSObject) and not isinstance(b, JSObject):
            return self.abstract_equals(to_primitive(a), b)
        if isinstance(b, JSObject) and not isinstance(a, JSObject):
            return self.abstract_equals(a, to_primitive(b))
        return False

    @staticmethod
    def _same_type_group(a, b):
        def group(v):
            if v is UNDEFINED:
                return "undef"
            if v is NULL:
                return "null"
            if isinstance(v, bool):
                return "bool"
            if isinstance(v, (int, float)):
                return "num"
            if isinstance(v, str):
                return "str"
            return "obj"
        ga, gb = group(a), group(b)
        return ga == gb and ga != "null" and ga != "undef"

    def instance_of(self, value, ctor):
        if not isinstance(value, JSObject):
            return False
        proto = self.get_property(ctor, "prototype") if isinstance(ctor, JSObject) else UNDEFINED
        if not isinstance(proto, JSObject):
            raise JSError(self.rt.type_error(
                "Function has no 'prototype' property"))
        obj = value.proto
        while obj is not None:
            if obj is proto:
                return True
            obj = obj.proto
        return False

    def has_property(self, obj, key):
        if isinstance(obj, JSObject):
            cur = obj
            while cur is not None:
                if cur.has_own(key):
                    return True
                if cur._host is not None and cur._host.js_host_has(key):
                    return True
                cur = cur.proto
            return False
        return False

    def _ev_logical(self, node, env):
        left = self.eval(node.left, env)
        if node.op == "&&":
            return self.eval(node.right, env) if to_boolean(left) else left
        return left if to_boolean(left) else self.eval(node.right, env)

    def _ev_cond(self, node, env):
        if to_boolean(self.eval(node.test, env)):
            return self.eval(node.cons, env)
        return self.eval(node.alt, env)

    def _ev_seq(self, node, env):
        value = UNDEFINED
        for expr in node.exprs:
            value = self.eval(expr, env)
        return value

    def _ev_assign(self, node, env):
        op = node.op
        if op == "=":
            value = self.eval(node.value, env)
        else:
            current = self.eval(node.target, env)
            right = self.eval(node.value, env)
            base_op = op[:-1]
            if base_op == "&&":
                value = right if to_boolean(current) else current
            elif base_op == "||":
                value = current if to_boolean(current) else right
            else:
                value = self.binary_op(base_op, current, right)
        self._assign_to(node.target, value, env)
        return value

    def _assign_to(self, target, value, env):
        if isinstance(target, ast.Ident):
            env.set(target.name, value)
            return
        if isinstance(target, ast.Member):
            base = self.eval(target.obj, env)
            key = self._member_key(target, env)
            self.put_property(base, key, value)
            return
        if isinstance(target, ast.Call) and len(target.args) == 1:
            # ASP's JScript accepts `Session("k") = v`: assign through the
            # default member of a host collection.
            base = self.eval(target.callee, env)
            key = self.eval(target.args[0], env)
            setter = getattr(base, "js_host_index_set", None)
            if setter is not None and setter(key, value, self.rt):
                return
            raise JSError(self.rt.type_error(
                "Assignment to a function result is not allowed"))
        raise JSError(self.rt.reference_error("Invalid assignment target"))
