"""AST node types for JScript.

Nodes are deliberately plain: a ``kind`` plus positional attributes, so the
evaluator can dispatch with ``isinstance`` and the compiler can build them
cheaply.  Every node carries the source line it started on, which is what the
ASP error page reports.
"""

from __future__ import annotations


class Node:
    __slots__ = ("line",)

    def __init__(self, line=0):
        self.line = line

    def __repr__(self):
        fields = getattr(self, "_fields", ())
        parts = ", ".join("%s=%r" % (f, getattr(self, f)) for f in fields)
        return "%s(%s)" % (type(self).__name__, parts)


class Expr(Node):
    pass


class Stmt(Node):
    pass


# -- expressions -----------------------------------------------------------

class Num(Expr):
    __slots__ = ("value",)
    _fields = ("value",)

    def __init__(self, value, line=0):
        super().__init__(line)
        self.value = value


class Str(Expr):
    __slots__ = ("value",)
    _fields = ("value",)

    def __init__(self, value, line=0):
        super().__init__(line)
        self.value = value


class Bool(Expr):
    __slots__ = ("value",)
    _fields = ("value",)

    def __init__(self, value, line=0):
        super().__init__(line)
        self.value = value


class NullLit(Expr):
    __slots__ = ()


class RegexLit(Expr):
    __slots__ = ("pattern", "flags")
    _fields = ("pattern", "flags")

    def __init__(self, pattern, flags, line=0):
        super().__init__(line)
        self.pattern = pattern
        self.flags = flags


class Ident(Expr):
    __slots__ = ("name",)
    _fields = ("name",)

    def __init__(self, name, line=0):
        super().__init__(line)
        self.name = name


class This(Expr):
    __slots__ = ()


class ArrayLit(Expr):
    __slots__ = ("items",)
    _fields = ("items",)

    def __init__(self, items, line=0):
        super().__init__(line)
        self.items = items          # list of Expr, or None for a hole


class ObjectLit(Expr):
    __slots__ = ("props",)
    _fields = ("props",)

    def __init__(self, props, line=0):
        super().__init__(line)
        self.props = props          # list of (key: str, value: Expr)


class FuncExpr(Expr):
    __slots__ = ("name", "params", "body", "source")
    _fields = ("name", "params")

    def __init__(self, name, params, body, source=None, line=0):
        super().__init__(line)
        self.name = name
        self.params = params
        self.body = body
        self.source = source


class Member(Expr):
    __slots__ = ("obj", "name", "computed")
    _fields = ("obj", "name", "computed")

    def __init__(self, obj, name, computed, line=0):
        super().__init__(line)
        self.obj = obj
        self.name = name            # str when not computed, Expr when computed
        self.computed = computed


class Call(Expr):
    __slots__ = ("callee", "args")
    _fields = ("callee", "args")

    def __init__(self, callee, args, line=0):
        super().__init__(line)
        self.callee = callee
        self.args = args


class New(Expr):
    __slots__ = ("callee", "args")
    _fields = ("callee", "args")

    def __init__(self, callee, args, line=0):
        super().__init__(line)
        self.callee = callee
        self.args = args


class Unary(Expr):
    __slots__ = ("op", "expr")
    _fields = ("op", "expr")

    def __init__(self, op, expr, line=0):
        super().__init__(line)
        self.op = op
        self.expr = expr


class Update(Expr):
    __slots__ = ("op", "prefix", "target")
    _fields = ("op", "prefix", "target")

    def __init__(self, op, prefix, target, line=0):
        super().__init__(line)
        self.op = op
        self.prefix = prefix
        self.target = target


class Binary(Expr):
    __slots__ = ("op", "left", "right")
    _fields = ("op", "left")

    def __init__(self, op, left, right, line=0):
        super().__init__(line)
        self.op = op
        self.left = left
        self.right = right


class Logical(Expr):
    __slots__ = ("op", "left", "right")
    _fields = ("op", "left", "right")

    def __init__(self, op, left, right, line=0):
        super().__init__(line)
        self.op = op
        self.left = left
        self.right = right


class Cond(Expr):
    __slots__ = ("test", "cons", "alt")
    _fields = ("test", "cons", "alt")

    def __init__(self, test, cons, alt, line=0):
        super().__init__(line)
        self.test = test
        self.cons = cons
        self.alt = alt


class Assign(Expr):
    __slots__ = ("op", "target", "value")
    _fields = ("op", "target")

    def __init__(self, op, target, value, line=0):
        super().__init__(line)
        self.op = op
        self.target = target
        self.value = value


class Seq(Expr):
    __slots__ = ("exprs",)
    _fields = ("exprs",)

    def __init__(self, exprs, line=0):
        super().__init__(line)
        self.exprs = exprs


# -- statements ------------------------------------------------------------

class Program(Node):
    __slots__ = ("body",)
    _fields = ("body",)

    def __init__(self, body, line=0):
        super().__init__(line)
        self.body = body


class Block(Stmt):
    __slots__ = ("body",)
    _fields = ("body",)

    def __init__(self, body, line=0):
        super().__init__(line)
        self.body = body


class VarDecl(Stmt):
    """``var a = 1, b;`` - declarations are hoisted, assignments are not."""
    __slots__ = ("decls",)
    _fields = ("decls",)

    def __init__(self, decls, line=0):
        super().__init__(line)
        self.decls = decls          # list of (name, init_expr_or_None)


class FuncDecl(Stmt):
    __slots__ = ("name", "params", "body", "source")
    _fields = ("name", "params")

    def __init__(self, name, params, body, source=None, line=0):
        super().__init__(line)
        self.name = name
        self.params = params
        self.body = body
        self.source = source


class ExprStmt(Stmt):
    __slots__ = ("expr",)
    _fields = ("expr",)

    def __init__(self, expr, line=0):
        super().__init__(line)
        self.expr = expr


class If(Stmt):
    __slots__ = ("test", "cons", "alt")
    _fields = ("test", "cons", "alt")

    def __init__(self, test, cons, alt, line=0):
        super().__init__(line)
        self.test = test
        self.cons = cons
        self.alt = alt


class For(Stmt):
    __slots__ = ("init", "test", "update", "body")
    _fields = ("init", "test", "update")

    def __init__(self, init, test, update, body, line=0):
        super().__init__(line)
        self.init = init            # VarDecl | Expr | None
        self.test = test
        self.update = update
        self.body = body


class ForIn(Stmt):
    __slots__ = ("target", "declare", "obj", "body", "each")
    _fields = ("target", "obj", "each")

    def __init__(self, target, declare, obj, body, each=False, line=0):
        super().__init__(line)
        self.target = target        # Ident or Member
        self.declare = declare      # True for `for (var k in o)`
        self.obj = obj
        self.body = body
        self.each = each            # JScript's `for each (... in ...)`


class While(Stmt):
    __slots__ = ("test", "body")
    _fields = ("test",)

    def __init__(self, test, body, line=0):
        super().__init__(line)
        self.test = test
        self.body = body


class DoWhile(Stmt):
    __slots__ = ("body", "test")
    _fields = ("test",)

    def __init__(self, body, test, line=0):
        super().__init__(line)
        self.body = body
        self.test = test


class Switch(Stmt):
    __slots__ = ("disc", "cases")
    _fields = ("disc", "cases")

    def __init__(self, disc, cases, line=0):
        super().__init__(line)
        self.disc = disc
        self.cases = cases          # list of (test_expr_or_None, [stmts])


class Break(Stmt):
    __slots__ = ("label",)
    _fields = ("label",)

    def __init__(self, label=None, line=0):
        super().__init__(line)
        self.label = label


class Continue(Stmt):
    __slots__ = ("label",)
    _fields = ("label",)

    def __init__(self, label=None, line=0):
        super().__init__(line)
        self.label = label


class Return(Stmt):
    __slots__ = ("expr",)
    _fields = ("expr",)

    def __init__(self, expr=None, line=0):
        super().__init__(line)
        self.expr = expr


class Throw(Stmt):
    __slots__ = ("expr",)
    _fields = ("expr",)

    def __init__(self, expr, line=0):
        super().__init__(line)
        self.expr = expr


class Try(Stmt):
    __slots__ = ("block", "catch_param", "catch_body", "finally_body")
    _fields = ("catch_param",)

    def __init__(self, block, catch_param, catch_body, finally_body, line=0):
        super().__init__(line)
        self.block = block
        self.catch_param = catch_param
        self.catch_body = catch_body
        self.finally_body = finally_body


class With(Stmt):
    __slots__ = ("obj", "body")
    _fields = ("obj",)

    def __init__(self, obj, body, line=0):
        super().__init__(line)
        self.obj = obj
        self.body = body


class Label(Stmt):
    __slots__ = ("name", "stmt")
    _fields = ("name",)

    def __init__(self, name, stmt, line=0):
        super().__init__(line)
        self.name = name
        self.stmt = stmt


class Empty(Stmt):
    __slots__ = ()

    def __init__(self, line=0):
        super().__init__(line)


class Debugger(Stmt):
    __slots__ = ()

    def __init__(self, line=0):
        super().__init__(line)


class SwitchCase:
    __slots__ = ("test", "body", "line")

    def __init__(self, test, body, line=0):
        self.test = test
        self.body = body
        self.line = line
