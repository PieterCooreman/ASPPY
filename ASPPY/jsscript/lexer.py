"""Tokenizer for JScript (ECMAScript 3 + ES5 subset).

The scanner is a single pass that produces a token list.  Deciding whether a
``/`` starts a regular expression or a division is the one context-sensitive
part of JavaScript lexing; here it is resolved with the classic "previous
significant token" rule, which is what real-world JScript code needs (the
remaining ambiguity only shows up in pathological code such as
``a = {} / 2``).
"""

from __future__ import annotations

from .values import JSParseError

KEYWORDS = {
    "break", "case", "catch", "continue", "default", "delete", "do", "else",
    "false", "finally", "for", "function", "if", "in", "instanceof", "new",
    "null", "return", "switch", "this", "throw", "true", "try", "typeof",
    "var", "void", "while", "with",
    # Reserved but unused; still keywords when lexing JScript.
    "class", "const", "debugger", "enum", "export", "extends", "import",
    "super", "implements", "interface", "let", "package", "private",
    "protected", "public", "static", "yield",
}

#: Keywords after which a ``/`` begins a regular expression literal.
_REGEX_AFTER_KEYWORDS = {
    "return", "typeof", "instanceof", "in", "of", "new", "delete", "void",
    "throw", "case", "do", "else", "yield",
}

PUNCTUATORS = sorted([
    ">>>=", "===", "!==", ">>>", "<<=", ">>=", "&&=", "||=",
    "==", "!=", "<=", ">=", "&&", "||", "++", "--", "+=", "-=", "*=", "/=",
    "%=", "&=", "|=", "^=", "<<", ">>",
    "{", "}", "(", ")", "[", "]", ";", ",", "<", ">", "+", "-", "*", "/",
    "%", "&", "|", "^", "!", "~", "?", ":", "=", ".",
], key=len, reverse=True)

#: Punctuators that can precede a regex literal (they never end an expression).
_REGEX_AFTER_PUNCT = {
    "(", "[", "{", ";", ",", ":", "?", "!", "~", "+", "-", "*", "/", "%",
    "&", "|", "^", "<", ">", "<=", ">=", "==", "!=", "===", "!==", "&&",
    "||", "<<", ">>", ">>>", "=", "+=", "-=", "*=", "/=", "%=", "&=", "|=",
    "^=", "<<=", ">>=", ">>>=", "return",
}

_ID_START = set("abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ_$")
_ID_PART = _ID_START | set("0123456789")
_DIGITS = set("0123456789")
_HEX = set("0123456789abcdefABCDEF")


class Token:
    __slots__ = ("kind", "value", "line", "col", "pos", "extra")

    def __init__(self, kind, value, line, col, pos, extra=None):
        self.kind = kind          # 'num' 'str' 'ident' 'kw' 'punct' 'regex' 'eof'
        self.value = value
        self.line = line
        self.col = col
        self.pos = pos
        self.extra = extra        # regex flags

    def __repr__(self):
        return "Token(%s, %r, %d:%d)" % (self.kind, self.value, self.line, self.col)

    def is_punct(self, *values):
        return self.kind == "punct" and self.value in values

    def is_kw(self, *values):
        return self.kind == "kw" and self.value in values


class Lexer:
    def __init__(self, source: str, filename: str = "<jscript>"):
        self.src = source
        self.filename = filename
        self.i = 0
        self.line = 1
        self.col = 1
        self.n = len(source)

    # -- low level ---------------------------------------------------------
    def _advance(self, count=1):
        for _ in range(count):
            if self.i >= self.n:
                return
            if self.src[self.i] == "\n":
                self.line += 1
                self.col = 1
            else:
                self.col += 1
            self.i += 1

    def error(self, msg, line=None, col=None):
        raise JSParseError("%s (%s, line %d)" % (msg, self.filename, line or self.line))

    def tokenize(self):
        tokens = []
        prev = None
        while True:
            tok = self._scan(prev)
            tokens.append(tok)
            if tok.kind == "eof":
                break
            prev = tok
        return tokens

    # -- scanner -----------------------------------------------------------
    def _scan(self, prev):
        self._skip_space()
        if self.i >= self.n:
            return Token("eof", None, self.line, self.col, self.i)

        start_line, start_col, start_pos = self.line, self.col, self.i
        ch = self.src[self.i]

        if ch in _ID_START or ch == "\\":
            return self._scan_ident(start_line, start_col, start_pos)
        if ch in _DIGITS or (ch == "." and self.i + 1 < self.n and self.src[self.i + 1] in _DIGITS):
            return self._scan_number(start_line, start_col, start_pos)
        if ch in "\"'":
            return self._scan_string(start_line, start_col, start_pos)
        if ch == "/" and self._regex_allowed(prev):
            tok = self._try_scan_regex(start_line, start_col, start_pos)
            if tok is not None:
                return tok
        return self._scan_punct(start_line, start_col, start_pos)

    def _skip_space(self):
        src = self.src
        while self.i < self.n:
            ch = src[self.i]
            if ch in " \t\v\f\u00a0\ufeff\u2028\u2029":
                self._advance()
            elif ch == "\r":
                self._advance()
            elif ch == "\n":
                self._advance()
            elif ch == "/" and self.i + 1 < self.n and src[self.i + 1] == "/":
                while self.i < self.n and src[self.i] not in "\r\n":
                    self._advance()
            elif ch == "/" and self.i + 1 < self.n and src[self.i + 1] == "*":
                self._advance(2)
                closed = False
                while self.i < self.n:
                    if src[self.i] == "*" and self.i + 1 < self.n and src[self.i + 1] == "/":
                        self._advance(2)
                        closed = True
                        break
                    self._advance()
                if not closed:
                    self.error("Unterminated comment")
            else:
                return

    def _scan_ident(self, line, col, pos):
        src = self.src
        out = []
        while self.i < self.n:
            ch = src[self.i]
            if ch in _ID_PART:
                out.append(ch)
                self._advance()
            elif ch == "\\" and src[self.i:self.i + 2] == "\\u":
                # \uXXXX escape inside an identifier (legal in ES3 identifiers).
                try:
                    cp = int(src[self.i + 2:self.i + 6], 16)
                except ValueError:
                    self.error("Invalid Unicode escape in identifier")
                out.append(chr(cp))
                self._advance(6)
            else:
                break
        name = "".join(out)
        if name in KEYWORDS:
            return Token("kw", name, line, col, pos)
        return Token("ident", name, line, col, pos)

    def _scan_number(self, line, col, pos):
        src = self.src
        start = self.i
        value = 0
        if src[self.i] == "0" and self.i + 1 < self.n and src[self.i + 1] in "xX":
            self._advance(2)
            digits_start = self.i
            while self.i < self.n and src[self.i] in _HEX:
                self._advance()
            if self.i == digits_start:
                self.error("Invalid hexadecimal literal")
            value = int(src[digits_start:self.i], 16)
            return Token("num", value, line, col, pos)
        is_float = False
        while self.i < self.n and src[self.i] in _DIGITS:
            self._advance()
        if self.i < self.n and src[self.i] == ".":
            is_float = True
            self._advance()
            while self.i < self.n and src[self.i] in _DIGITS:
                self._advance()
        if self.i < self.n and src[self.i] in "eE":
            nxt = src[self.i + 1] if self.i + 1 < self.n else ""
            nxt2 = src[self.i + 2] if self.i + 2 < self.n else ""
            if nxt in _DIGITS or (nxt in "+-" and nxt2 in _DIGITS):
                is_float = True
                self._advance(2)
                while self.i < self.n and src[self.i] in _DIGITS:
                    self._advance()
        text = src[start:self.i]
        if is_float:
            value = float(text)
            if value.is_integer() and abs(value) < 1e15:
                value = int(value) if abs(value) < 2 ** 53 else value
        else:
            if len(text) > 1 and text[0] == "0" and text.isdigit():
                # Legacy octal (JScript accepts it, like all ES3 engines).
                try:
                    value = int(text, 8)
                except ValueError:
                    value = int(text)
            else:
                value = int(text)
        if self.i < self.n and src[self.i] in _ID_START:
            self.error("Invalid number literal: missing operator before '%s'" % src[self.i])
        return Token("num", value, line, col, pos)

    _SIMPLE_ESCAPES = {
        "b": "\b", "f": "\f", "n": "\n", "r": "\r", "t": "\t", "v": "\v",
        "0": "\0", "\\": "\\", "'": "'", '"': '"', "/": "/",
    }

    def _scan_string(self, line, col, pos):
        src = self.src
        quote = src[self.i]
        self._advance()
        out = []
        while True:
            if self.i >= self.n:
                self.error("Unterminated string literal", line, col)
            ch = src[self.i]
            if ch == quote:
                self._advance()
                break
            if ch == "\\":
                self._advance()
                if self.i >= self.n:
                    self.error("Unterminated string literal", line, col)
                esc = src[self.i]
                if esc == "\r":
                    self._advance()
                    if self.i < self.n and src[self.i] == "\n":
                        self._advance()
                    continue
                if esc == "\n":
                    self._advance()
                    continue
                if esc in "xu":
                    digits = 2 if esc == "x" else 4
                    raw = src[self.i + 1:self.i + 1 + digits]
                    if len(raw) == digits and all(c in _HEX for c in raw):
                        out.append(chr(int(raw, 16)))
                        self._advance(digits + 1)
                        continue
                    # Not a valid escape: JScript keeps it literally.
                    out.append(esc)
                    self._advance()
                    continue
                if esc in "01234567":
                    digits = ""
                    while len(digits) < 3 and self.i < self.n and src[self.i] in "01234567":
                        digits += src[self.i]
                        self._advance()
                    out.append(chr(int(digits, 8)))
                    continue
                out.append(self._SIMPLE_ESCAPES.get(esc, esc))
                self._advance()
                continue
            out.append(ch)
            self._advance()
        return Token("str", "".join(out), line, col, pos)

    def _regex_allowed(self, prev):
        if prev is None:
            return True
        if prev.kind == "punct":
            return prev.value in _REGEX_AFTER_PUNCT
        if prev.kind == "kw":
            return prev.value in _REGEX_AFTER_KEYWORDS
        return False

    def _try_scan_regex(self, line, col, pos):
        src = self.src
        save = (self.i, self.line, self.col)
        self._advance()  # '/'
        out = []
        in_class = False
        while True:
            if self.i >= self.n:
                self.i, self.line, self.col = save
                return None
            ch = src[self.i]
            if ch in "\r\n":
                self.i, self.line, self.col = save
                return None
            if ch == "\\":
                if self.i + 1 >= self.n:
                    self.i, self.line, self.col = save
                    return None
                out.append(ch)
                out.append(src[self.i + 1])
                self._advance(2)
                continue
            if ch == "[":
                in_class = True
            elif ch == "]":
                in_class = False
            elif ch == "/" and not in_class:
                self._advance()
                break
            out.append(ch)
            self._advance()
        flags = []
        while self.i < self.n and src[self.i] in _ID_PART:
            flags.append(src[self.i])
            self._advance()
        flag_str = "".join(flags)
        for f in flag_str:
            if f not in "gim":
                self.error("Invalid regular expression flag '%s'" % f, line, col)
        return Token("regex", "".join(out), line, col, pos, flag_str)

    def _scan_punct(self, line, col, pos):
        src = self.src
        for p in PUNCTUATORS:
            if src.startswith(p, self.i):
                self._advance(len(p))
                return Token("punct", p, line, col, pos)
        self.error("Unexpected character %r" % src[self.i], line, col)


def tokenize(source: str, filename: str = "<jscript>"):
    return Lexer(source, filename).tokenize()
