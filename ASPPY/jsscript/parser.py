"""Recursive-descent parser for JScript (ECMAScript 3 + ES5 subset)."""

from __future__ import annotations

from . import ast
from .lexer import Lexer, Token
from .values import JSParseError

_ASSIGN_OPS = {
    "=", "+=", "-=", "*=", "/=", "%=", "<<=", ">>=", ">>>=", "&=", "|=", "^=",
    "&&=", "||=",
}

_BINARY_PRECEDENCE = [
    ("||",),
    ("&&",),
    ("|",),
    ("^",),
    ("&",),
    ("==", "!=", "===", "!=="),
    ("<", ">", "<=", ">=", "instanceof", "in"),
    ("<<", ">>", ">>>"),
    ("+", "-"),
    ("*", "/", "%"),
]


class Parser:
    def __init__(self, source: str, filename: str = "<jscript>", asp_mode: bool = False):
        self.src = source
        self.filename = filename
        self.tokens = Lexer(source, filename).tokenize()
        #: ASP compatibility: allows Session("k") = v, which IIS accepts.
        self.asp_mode = asp_mode
        self.i = 0

    # -- token helpers -----------------------------------------------------
    @property
    def tok(self) -> Token:
        return self.tokens[self.i]

    def peek(self, offset=1) -> Token:
        j = self.i + offset
        if j >= len(self.tokens):
            return self.tokens[-1]
        return self.tokens[j]

    def advance(self) -> Token:
        tok = self.tokens[self.i]
        if self.i < len(self.tokens) - 1:
            self.i += 1
        return tok

    def error(self, msg, tok=None):
        tok = tok or self.tok
        raise JSParseError("%s (%s, line %d)" % (msg, self.filename, tok.line))

    def expect_punct(self, value) -> Token:
        if not self.tok.is_punct(value):
            self.error("Expected '%s' but found %s" % (value, self._describe(self.tok)))
        return self.advance()

    def expect_kw(self, value) -> Token:
        if not self.tok.is_kw(value):
            self.error("Expected '%s' but found %s" % (value, self._describe(self.tok)))
        return self.advance()

    @staticmethod
    def _describe(tok):
        if tok.kind == "eof":
            return "end of input"
        if tok.kind == "str":
            return "string literal"
        if tok.kind == "regex":
            return "regular expression"
        return "'%s'" % (tok.value,)

    def at_punct(self, *values):
        return self.tok.kind == "punct" and self.tok.value in values

    def at_kw(self, *values):
        return self.tok.kind == "kw" and self.tok.value in values

    def _newline_before(self, tok=None):
        tok = tok or self.tok
        if self.i == 0:
            return False
        return self.tokens[self.i - 1].line != tok.line

    def semicolon(self):
        """Consume a statement terminator, applying automatic insertion."""
        if self.at_punct(";"):
            self.advance()
            return
        if self.tok.kind == "eof" or self.at_punct("}"):
            return
        if self._newline_before():
            return
        self.error("Expected ';' but found %s" % self._describe(self.tok))

    def identifier(self):
        if self.tok.kind == "ident":
            return self.advance().value
        if self.tok.kind == "kw" and self.tok.value in ("get", "set", "of", "let"):
            return self.advance().value
        self.error("Expected identifier but found %s" % self._describe(self.tok))

    def member_name(self):
        """属性名：ES3 允许保留字出现在成员访问（obj.delete / obj.in / obj.super）。"""
        if self.tok.kind == "ident" or self.tok.kind == "kw":
            return self.advance().value
        self.error("Expected identifier but found %s" % self._describe(self.tok))

    # -- entry point -------------------------------------------------------
    def parse_program(self) -> ast.Program:
        body = []
        while self.tok.kind != "eof":
            body.append(self.parse_statement())
        return ast.Program(body, 1)

    # -- statements --------------------------------------------------------
    def parse_statement(self):
        tok = self.tok
        if tok.kind == "punct":
            if tok.value == "{":
                return self.parse_block()
            if tok.value == ";":
                self.advance()
                return ast.Empty(tok.line)
        if tok.kind == "kw":
            kw = tok.value
            if kw == "var":
                decl = self.parse_var_statement()
                self.semicolon()
                return decl
            if kw == "function":
                return self.parse_function_declaration()
            if kw == "if":
                return self.parse_if()
            if kw == "for":
                return self.parse_for()
            if kw == "while":
                return self.parse_while()
            if kw == "do":
                return self.parse_do()
            if kw == "continue":
                self.advance()
                label = None
                if self.tok.kind == "ident" and not self._newline_before():
                    label = self.advance().value
                self.semicolon()
                return ast.Continue(label, tok.line)
            if kw == "break":
                self.advance()
                label = None
                if self.tok.kind == "ident" and not self._newline_before():
                    label = self.advance().value
                self.semicolon()
                return ast.Break(label, tok.line)
            if kw == "return":
                self.advance()
                expr = None
                if not self.at_punct(";", "}") and self.tok.kind != "eof" and not self._newline_before():
                    expr = self.parse_expression()
                self.semicolon()
                return ast.Return(expr, tok.line)
            if kw == "with":
                self.advance()
                self.expect_punct("(")
                obj = self.parse_expression()
                self.expect_punct(")")
                body = self.parse_statement()
                return ast.With(obj, body, tok.line)
            if kw == "switch":
                return self.parse_switch()
            if kw == "throw":
                self.advance()
                if self._newline_before():
                    self.error("Illegal newline after throw")
                expr = self.parse_expression()
                self.semicolon()
                return ast.Throw(expr, tok.line)
            if kw == "try":
                return self.parse_try()
            if kw == "debugger":
                self.advance()
                self.semicolon()
                return ast.Debugger(tok.line)
        # Labelled statement: IDENT ':'
        if tok.kind == "ident" and self.peek().is_punct(":"):
            name = self.advance().value
            self.advance()  # ':'
            stmt = self.parse_statement()
            return ast.Label(name, stmt, tok.line)

        expr = self.parse_expression()
        self.semicolon()
        return ast.ExprStmt(expr, tok.line)

    def parse_block(self):
        line = self.tok.line
        self.expect_punct("{")
        body = []
        while not self.at_punct("}"):
            if self.tok.kind == "eof":
                self.error("Unexpected end of input: missing '}'")
            body.append(self.parse_statement())
        self.advance()
        return ast.Block(body, line)

    def parse_var_statement(self):
        line = self.tok.line
        self.expect_kw("var")
        decls = []
        while True:
            name = self.identifier()
            init = None
            if self.at_punct("="):
                self.advance()
                init = self.parse_assignment()
            decls.append((name, init))
            if self.at_punct(","):
                self.advance()
                continue
            break
        return ast.VarDecl(decls, line)

    def parse_function_declaration(self):
        start = self.tok.pos
        line = self.tok.line
        self.expect_kw("function")
        name = self.identifier()
        params, body = self.parse_function_rest()
        return ast.FuncDecl(name, params, body, source=self.src[start:self._last_end()], line=line)

    def _last_end(self):
        prev = self.tokens[self.i - 1]
        return prev.pos + len(str(prev.value if prev.value is not None else ""))

    def parse_function_rest(self):
        self.expect_punct("(")
        params = []
        if not self.at_punct(")"):
            while True:
                params.append(self.identifier())
                if self.at_punct(","):
                    self.advance()
                    continue
                break
        self.expect_punct(")")
        body = self.parse_block()
        return params, body

    def parse_if(self):
        line = self.tok.line
        self.expect_kw("if")
        self.expect_punct("(")
        test = self.parse_expression()
        self.expect_punct(")")
        cons = self.parse_statement()
        alt = None
        if self.at_kw("else"):
            self.advance()
            alt = self.parse_statement()
        return ast.If(test, cons, alt, line)

    def parse_while(self):
        line = self.tok.line
        self.expect_kw("while")
        self.expect_punct("(")
        test = self.parse_expression()
        self.expect_punct(")")
        body = self.parse_statement()
        return ast.While(test, body, line)

    def parse_do(self):
        line = self.tok.line
        self.expect_kw("do")
        body = self.parse_statement()
        self.expect_kw("while")
        self.expect_punct("(")
        test = self.parse_expression()
        self.expect_punct(")")
        if self.at_punct(";"):
            self.advance()
        return ast.DoWhile(body, test, line)

    def parse_for(self):
        line = self.tok.line
        self.expect_kw("for")
        each = False
        if self.tok.value == "each" and self.tok.kind in ("kw", "ident"):
            # JScript's own extension: for each (var v in arr).
            self.advance()
            each = True
        self.expect_punct("(")
        declare = False
        init = None
        if self.at_kw("var"):
            self.advance()
            declare = True
            name = self.identifier()
            # `for (var k in o)` vs `for (var i = 0; ...)`
            if self.at_kw("in"):
                self.advance()
                obj = self.parse_expression()
                self.expect_punct(")")
                body = self.parse_statement()
                return ast.ForIn(ast.Ident(name, line), True, obj, body, each, line)
            decls = []
            init_expr = None
            if self.at_punct("="):
                self.advance()
                init_expr = self.parse_assignment()
            decls.append((name, init_expr))
            while self.at_punct(","):
                self.advance()
                n2 = self.identifier()
                e2 = None
                if self.at_punct("="):
                    self.advance()
                    e2 = self.parse_assignment()
                decls.append((n2, e2))
            init = ast.VarDecl(decls, line)
        elif not self.at_punct(";"):
            expr = self.parse_expression(no_in=True)
            if self.at_kw("in"):
                self.advance()
                obj = self.parse_expression()
                self.expect_punct(")")
                body = self.parse_statement()
                return ast.ForIn(expr, False, obj, body, each, line)
            init = ast.ExprStmt(expr, line)
        self.expect_punct(";")
        test = None
        if not self.at_punct(";"):
            test = self.parse_expression()
        self.expect_punct(";")
        update = None
        if not self.at_punct(")"):
            update = self.parse_expression()
        self.expect_punct(")")
        body = self.parse_statement()
        return ast.For(init, test, update, body, line)

    def parse_switch(self):
        line = self.tok.line
        self.expect_kw("switch")
        self.expect_punct("(")
        disc = self.parse_expression()
        self.expect_punct(")")
        self.expect_punct("{")
        cases = []
        while not self.at_punct("}"):
            case_line = self.tok.line
            if self.at_kw("case"):
                self.advance()
                test = self.parse_expression()
                self.expect_punct(":")
            elif self.at_kw("default"):
                self.advance()
                self.expect_punct(":")
                test = None
            else:
                self.error("Expected 'case' or 'default' in switch")
            body = []
            while not self.at_punct("}") and not self.at_kw("case", "default"):
                if self.tok.kind == "eof":
                    self.error("Unexpected end of input in switch")
                body.append(self.parse_statement())
            cases.append(ast.SwitchCase(test, body, case_line))
        self.advance()
        return ast.Switch(disc, cases, line)

    def parse_try(self):
        line = self.tok.line
        self.expect_kw("try")
        block = self.parse_block()
        param = None
        catch_body = None
        finally_body = None
        if self.at_kw("catch"):
            self.advance()
            self.expect_punct("(")
            param = self.identifier()
            self.expect_punct(")")
            catch_body = self.parse_block()
        if self.at_kw("finally"):
            self.advance()
            finally_body = self.parse_block()
        if catch_body is None and finally_body is None:
            self.error("Missing 'catch' or 'finally' after 'try'")
        return ast.Try(block, param, catch_body, finally_body, line)

    # -- expressions -------------------------------------------------------
    def parse_expression(self, no_in=False):
        line = self.tok.line
        expr = self.parse_assignment(no_in)
        if self.at_punct(","):
            exprs = [expr]
            while self.at_punct(","):
                self.advance()
                exprs.append(self.parse_assignment(no_in))
            return ast.Seq(exprs, line)
        return expr

    def parse_assignment(self, no_in=False):
        left = self.parse_conditional(no_in)
        tok = self.tok
        if tok.kind == "punct" and tok.value in _ASSIGN_OPS:
            op = tok.value
            self.advance()
            right = self.parse_assignment(no_in)
            if not isinstance(left, (ast.Ident, ast.Member)):
                # `Session("k") = v` - assigning through a default member is not
                # ECMAScript, but IIS's ASP flavour of JScript accepts it, so
                # the ASP pipeline enables it (asp_mode).  The compound forms
                # (`Session("n") += 1`) are accepted there too.
                if not (self.asp_mode and isinstance(left, ast.Call)
                        and len(left.args) == 1):
                    self.error("Invalid assignment target", tok)
            return ast.Assign(op, left, right, tok.line)
        return left

    def parse_conditional(self, no_in=False):
        test = self.parse_binary(0, no_in)
        if self.at_punct("?"):
            self.advance()
            cons = self.parse_assignment(no_in)
            self.expect_punct(":")
            alt = self.parse_assignment(no_in)
            return ast.Cond(test, cons, alt, test.line)
        return test

    def parse_binary(self, level, no_in=False):
        if level >= len(_BINARY_PRECEDENCE):
            return self.parse_unary()
        ops = _BINARY_PRECEDENCE[level]
        left = self.parse_binary(level + 1, no_in)
        while True:
            tok = self.tok
            matched = None
            if tok.kind == "punct" and tok.value in ops:
                matched = tok.value
            elif tok.kind == "kw" and tok.value in ops:
                if tok.value == "in" and no_in:
                    break
                matched = tok.value
            if matched is None:
                return left
            self.advance()
            right = self.parse_binary(level + 1, no_in)
            if matched in ("&&", "||"):
                left = ast.Logical(matched, left, right, tok.line)
            else:
                left = ast.Binary(matched, left, right, tok.line)
        return left

    def parse_unary(self):
        tok = self.tok
        if tok.kind == "punct" and tok.value in ("!", "~", "+", "-"):
            self.advance()
            return ast.Unary(tok.value, self.parse_unary(), tok.line)
        if tok.kind == "punct" and tok.value in ("++", "--"):
            self.advance()
            target = self.parse_unary()
            if not isinstance(target, (ast.Ident, ast.Member)) and \
                    not self._asp_call_target(target):
                self.error("Invalid increment/decrement target", tok)
            return ast.Update(tok.value, True, target, tok.line)
        if tok.kind == "kw" and tok.value in ("typeof", "void", "delete"):
            self.advance()
            return ast.Unary(tok.value, self.parse_unary(), tok.line)
        expr = self.parse_left_hand_side()
        tok = self.tok
        if tok.kind == "punct" and tok.value in ("++", "--") and not self._newline_before():
            self.advance()
            if not isinstance(expr, (ast.Ident, ast.Member)) and \
                    not self._asp_call_target(expr):
                self.error("Invalid increment/decrement target", tok)
            return ast.Update(tok.value, False, expr, tok.line)
        return expr

    def _asp_call_target(self, node):
        """``Session("n")++`` - a default-member target, ASP flavour only."""
        return (self.asp_mode and isinstance(node, ast.Call)
                and len(node.args) == 1)

    def parse_left_hand_side(self):
        if self.at_kw("new"):
            expr = self.parse_new()
        else:
            expr = self.parse_primary()
        return self.parse_call_tail(expr)

    def parse_new(self):
        tok = self.expect_kw("new")
        if self.at_kw("new"):
            callee = self.parse_new()
        else:
            callee = self.parse_primary()
        # member accesses bind tighter than `new`'s argument list
        while True:
            if self.at_punct("."):
                self.advance()
                name = self.member_name()
                callee = ast.Member(callee, name, False, tok.line)
            elif self.at_punct("["):
                self.advance()
                idx = self.parse_expression()
                self.expect_punct("]")
                callee = ast.Member(callee, idx, True, tok.line)
            else:
                break
        args = []
        if self.at_punct("("):
            args = self.parse_arguments()
        return ast.New(callee, args, tok.line)

    def parse_call_tail(self, expr):
        while True:
            if self.at_punct("."):
                line = self.advance().line
                name = self.member_name()
                expr = ast.Member(expr, name, False, line)
            elif self.at_punct("["):
                line = self.advance().line
                idx = self.parse_expression()
                self.expect_punct("]")
                expr = ast.Member(expr, idx, True, line)
            elif self.at_punct("("):
                line = self.tok.line
                args = self.parse_arguments()
                expr = ast.Call(expr, args, line)
            else:
                return expr

    def parse_arguments(self):
        self.expect_punct("(")
        args = []
        if not self.at_punct(")"):
            while True:
                args.append(self.parse_assignment())
                if self.at_punct(","):
                    self.advance()
                    continue
                break
        self.expect_punct(")")
        return args

    def parse_primary(self):
        tok = self.tok
        if tok.kind == "num":
            self.advance()
            return ast.Num(tok.value, tok.line)
        if tok.kind == "str":
            self.advance()
            return ast.Str(tok.value, tok.line)
        if tok.kind == "regex":
            self.advance()
            return ast.RegexLit(tok.value, tok.extra or "", tok.line)
        if tok.kind == "ident":
            self.advance()
            return ast.Ident(tok.value, tok.line)
        if tok.kind == "kw":
            kw = tok.value
            if kw == "true":
                self.advance()
                return ast.Bool(True, tok.line)
            if kw == "false":
                self.advance()
                return ast.Bool(False, tok.line)
            if kw == "null":
                self.advance()
                return ast.NullLit(tok.line)
            if kw == "this":
                self.advance()
                return ast.This(tok.line)
            if kw == "function":
                return self.parse_function_expression()
        if tok.kind == "punct":
            if tok.value == "(":
                self.advance()
                expr = self.parse_expression()
                self.expect_punct(")")
                return expr
            if tok.value == "[":
                return self.parse_array_literal()
            if tok.value == "{":
                return self.parse_object_literal()
        self.error("Unexpected %s" % self._describe(tok))

    def parse_function_expression(self):
        start = self.tok.pos
        line = self.tok.line
        self.expect_kw("function")
        name = ""
        if self.tok.kind == "ident":
            name = self.advance().value
        params, body = self.parse_function_rest()
        source = self.src[start:self._last_end()]
        return ast.FuncExpr(name, params, body, source=source, line=line)

    def parse_array_literal(self):
        line = self.tok.line
        self.expect_punct("[")
        items = []
        while not self.at_punct("]"):
            if self.at_punct(","):
                self.advance()
                items.append(None)
                continue
            items.append(self.parse_assignment())
            if self.at_punct(","):
                self.advance()
                continue
            break
        self.expect_punct("]")
        return ast.ArrayLit(items, line)

    def parse_object_literal(self):
        line = self.tok.line
        self.expect_punct("{")
        props = []
        while not self.at_punct("}"):
            tok = self.tok
            if tok.kind in ("ident", "kw"):
                key = str(tok.value)
                self.advance()
            elif tok.kind == "str":
                key = tok.value
                self.advance()
            elif tok.kind == "num":
                key = str(tok.value)
                self.advance()
            else:
                self.error("Invalid object literal key")
            self.expect_punct(":")
            value = self.parse_assignment()
            props.append((key, value))
            if self.at_punct(","):
                self.advance()
                continue
            break
        self.expect_punct("}")
        return ast.ObjectLit(props, line)


def parse(source: str, filename: str = "<jscript>", asp_mode: bool = False) -> ast.Program:
    return Parser(source, filename, asp_mode).parse_program()


def parse_expression(source: str, filename: str = "<jscript>", asp_mode: bool = False) -> ast.Expr:
    p = Parser(source, filename, asp_mode)
    expr = p.parse_expression()
    if p.tok.kind != "eof":
        p.error("Unexpected %s after expression" % Parser._describe(p.tok))
    return expr
