"""ASP page parsing/execution (HTML + VBScript blocks) without Python exec."""

from __future__ import annotations

from dataclasses import dataclass
import hashlib
import os
import re
from typing import List

from .parser import Parser, ParseError
from .ast_nodes import SubDef, FuncDef, ClassDef, OptionExplicitStmt
from .vm.interpreter import VBScriptRuntimeError
from .vb_errors import VBScriptCompilationError
from .asp_include import _INCLUDE_RE, resolve_include_path, _read_text_best_effort, expand_includes_with_deps
from .asp_cache import get_cached_monolithic_nodes


@dataclass
class HtmlNode:
    text: str
    start_line: int = 0
    start_col: int = 0


@dataclass
class ScriptNode:
    code: str
    start_line: int
    start_col: int
    program: List[object] | None = None  # Cached AST
    #: 'vbscript' or 'jscript'.  A page-level <%@ LANGUAGE=... %> sets the
    #: default for <% %> blocks; <script runat="server" language="..."> blocks
    #: carry their own language.
    language: str = "vbscript"
    #: Set when the block came from <script runat="server" src="...">.
    src: str | None = None
    #: Absolute path of the SRC file, filled in once the docroot is known.
    src_path: str | None = None
    #: True for <script runat="server"> blocks.  Their functions are hoisted
    #: first; a block written in the page's own language runs in document order
    #: with the inline code, one written in ANOTHER language runs before all of
    #: it (both rules are IIS's, see ASPPageRunner / PR #30 review item 10).
    server_block: bool = False
    #: For a JScript unit: generated code line -> line in the .asp file.
    line_map: List[int] | None = None


@dataclass
class ExprNode:
    expr: str
    start_line: int
    start_col: int
    language: str = "vbscript"


@dataclass
class DirectiveNode:
    """A page-level <%@ ... %> directive carrying LCID and/or CODEPAGE.

    Kept as its own node rather than lowered into VBScript because a
    synthesised assignment would sit in front of `Option Explicit`, which must
    be the first statement of the page.
    """
    lcid: int | None
    codepage: int | None
    start_line: int = 0
    start_col: int = 0
    #: Page script language (already normalised to 'vbscript'/'jscript'), or
    #: None when the directive did not set one.
    language: str | None = None


@dataclass
class IncludeNode:
    path: str  # absolute physical path
    virtual: str  # virtual path
    start_line: int = 0
    start_col: int = 0
    #: Language of the including page, applied to the fragment's inline code.
    language: str = "vbscript"


# ---------------------------------------------------------------------------
# Module-level granular AST cache: source_hash -> (prog, vbs_src)
# Avoids re-parsing unchanged pages on every request.
# ---------------------------------------------------------------------------

import threading as _threading
from collections import OrderedDict as _OrderedDict

_granular_ast_lock = _threading.RLock()
_granular_ast_cache: _OrderedDict = _OrderedDict()
_GRANULAR_CACHE_MAX = int(os.environ.get('ASP_PY_CACHE_SIZE', '1000'))


#: Attributes inside an ASP page directive: NAME=value / NAME="value".
_DIRECTIVE_ATTR_RE = re.compile(r'([A-Za-z_]+)\s*=\s*("[^"]*"|\'[^\']*\'|[^\s%]+)')

def _hash_nodes(nodes) -> str:
    """Produce a stable hash key from a list of ASP nodes."""
    h = hashlib.blake2b(digest_size=16)  # faster than MD5, 128-bit
    for n in nodes:
        if isinstance(n, ScriptNode):
            h.update(b'S')
            h.update((n.language or "vbscript").encode())
            h.update(b'1' if n.server_block else b'0')
            h.update((n.src or "").encode('utf-8', errors='replace'))
            h.update(n.code.encode('utf-8', errors='replace'))
        elif isinstance(n, ExprNode):
            h.update(b'E')
            h.update((n.language or "vbscript").encode())
            h.update(n.expr.encode('utf-8', errors='replace'))
        elif isinstance(n, HtmlNode):
            h.update(b'H')
            h.update(n.text.encode('utf-8', errors='replace'))
        elif isinstance(n, DirectiveNode):
            h.update(b'D')
            h.update(("%s|%s|%s" % (n.lcid, n.codepage, n.language)).encode())
    return h.hexdigest()


def compile_asp_nodes_cached(nodes) -> tuple[list, str]:
    """Cache-aware wrapper around compile_asp_nodes.

    Thread-safe LRU cache for compiled VBScript ASTs.
    """
    key = _hash_nodes(nodes)
    with _granular_ast_lock:
        cached = _granular_ast_cache.get(key)
        if cached is not None:
            _granular_ast_cache.move_to_end(key)
            return cached

    result = compile_asp_nodes(nodes)

    with _granular_ast_lock:
        _granular_ast_cache[key] = result
        _granular_ast_cache.move_to_end(key)
        while len(_granular_ast_cache) > _GRANULAR_CACHE_MAX:
            _granular_ast_cache.popitem(last=False)

    return result


def _find_asp_block_end(text: str, start: int) -> int:
    i = start + 2
    in_str = False
    in_comment = False
    while i < len(text) - 1:
        ch = text[i]
        if in_comment:
            if ch == '%' and text[i + 1] == '>':
                return i
            if ch == '\n':
                in_comment = False
            i += 1
            continue
        if in_str:
            if ch == '"':
                if i + 1 < len(text) and text[i + 1] == '"':
                    i += 2
                    continue
                in_str = False
            elif ch == '\n' or ch == '\r':
                # VBScript strings cannot span lines; if we hit a newline,
                # we assume the string ended (with an error) to allow finding '%>'.
                in_str = False
            i += 1
            continue

        if ch == '"':
            in_str = True
            i += 1
            continue
        if ch == "'":
            in_comment = True
            i += 1
            continue
        if (ch == 'R' or ch == 'r') and text[i:i + 3].lower() == 'rem':
            prev = text[i - 1] if i > start + 2 else ''
            nxt = text[i + 3] if i + 3 < len(text) else ''
            if (i == start + 2 or prev in ' \t\r\n:') and (nxt in ' \t\r\n'):
                in_comment = True
                i += 3
                continue
        if ch == '%' and text[i + 1] == '>':
            return i
        i += 1
    return -1


def parse_asp_file_to_nodes(path: str, docroot: str, current_virtual: str,
                            page_language: str | None = None) -> List[object]:
    """Read file and parse into nodes (HTML, Script, Expr, Include).

    ``page_language`` is the language of the page that pulled this file in.
    An include fragment has no directive of its own and, because #include is
    textual, it must be compiled in the includer's language - so a .inc shared
    by a JScript page runs as JScript there.
    """
    text = _read_text_best_effort(path)
    nodes = parse_asp_page(text, page_language=page_language)
    # Inline code in this file runs in the file's own language (its directive,
    # else the includer's, else VBScript). Includes it pulls in inherit that.
    effective_language = _page_language(text) or page_language or "vbscript"

    # Post-process HTML nodes to find Includes
    final_nodes = []

    def advance_loc(txt, ln, cl):
        for ch in txt:
            if ch == '\n':
                ln += 1
                cl = 1
            else:
                cl += 1
        return ln, cl

    for n in nodes:
        if isinstance(n, HtmlNode):
            # Split by include regex
            parts = []
            last_pos = 0

            cur_line = n.start_line
            cur_col = n.start_col

            for m in _INCLUDE_RE.finditer(n.text):
                # Add text before include
                pre_text = n.text[last_pos:m.start()]

                if pre_text:
                    # Strip leading whitespace-only content before an IncludeNode
                    # (to match IIS behavior of stripping whitespace around includes)
                    stripped_pre = pre_text.lstrip(' \t\r\n')
                    if stripped_pre:
                        parts.append(HtmlNode(pre_text, cur_line, cur_col))
                    # else: whitespace-only, drop it

                # Resolve include

                # Resolve include
                kind = m.group(1)
                val = m.group(2) or m.group(3) or m.group(4) or ""
                phys, virt = resolve_include_path(kind, val, path, docroot, current_virtual)
                parts.append(IncludeNode(phys, virt, cur_line, cur_col,
                                         language=effective_language))

                # Advance over include text
                match_text = m.group(0)
                cur_line, cur_col = advance_loc(match_text, cur_line, cur_col)

                last_pos = m.end()

            # Add remaining text
            tail = n.text[last_pos:]
            if tail:
                # Strip whitespace-only tail that follows an IncludeNode
                # (to match the IIS behavior of stripping whitespace after includes)
                if not tail.strip(' \t\r\n'):
                    # Only whitespace - skip it
                    pass
                else:
                    parts.append(HtmlNode(tail, cur_line, cur_col))

            final_nodes.extend(parts)
        elif isinstance(n, ScriptNode):
            final_nodes.append(n)
        else:
            final_nodes.append(n)



    # Attempt Granular Compilation
    # If any block fails to compile, we fallback to Monolithic Compilation (expand includes).

    merged_nodes = []
    current_block = []
    # Option Explicit placement is a page-wide rule on IIS, but a granular page
    # is compiled one block at a time - carry the state across the blocks.
    oe_state = {"code": False, "explicit": False}

    # A block of nodes is compiled into one script unit per language: the
    # page's own language covers the inline <% %> code plus the literal HTML
    # around it, and every <script runat="server" language="..."> block that
    # uses a different engine becomes its own unit (IIS compiles them
    # separately too).

    def flush_block_granular():
        if not current_block:
            return
        for unit_lang, unit_nodes, is_server in split_units(current_block):
            start_line = _unit_start_line(unit_nodes)
            start_col = int(getattr(unit_nodes[0], 'start_col', 1) or 1)
            if unit_lang == 'jscript':
                code, line_map = build_jscript_unit(unit_nodes)
                program = compile_jscript(code, current_virtual, line_map)
            else:
                oe_state["code"], oe_state["explicit"] = \
                    validate_option_explicit_placement(
                        unit_nodes, saw_code=oe_state["code"],
                        saw_option_explicit=oe_state["explicit"])
                code = build_vbscript_from_nodes(unit_nodes)
                program = Parser(code).parse_program()
            merged_nodes.append(ScriptNode(code, start_line, start_col,
                                           program=program,
                                           language=unit_lang,
                                           server_block=is_server,
                                           line_map=(line_map if unit_lang == 'jscript' else None)))
        current_block.clear()

    # <script runat="server" src="file"> blocks: read the file now that the
    # docroot is known, so the block behaves like an inline block placed here.
    for n in final_nodes:
        if isinstance(n, ScriptNode) and n.src:
            _load_script_src(n, path, docroot, current_virtual)

    try:
        # Clone list logic for test: if strict checking is needed, we could verify blocks first.
        # But compile_asp_nodes performs parsing.

        # NOTE: If we are here, we are assuming we can link granularly.
        # If 'path' is a root file, we process its includes.
        # If the includes have split blocks, 'flush_block_granular' might not detect it
        # until the include itself is parsed?
        # Actually, granular execution parses includes *separately*.
        # So we only care if *this file* has syntax errors (incomplete blocks).

        for n in final_nodes:
            if isinstance(n, IncludeNode):
                flush_block_granular()
                merged_nodes.append(n)
            else:
                current_block.append(n)
        flush_block_granular()
        return merged_nodes

    except (ParseError, VBScriptRuntimeError, Exception) as gran_err:
        # Fallback: The file is not granular-compatible (e.g. split blocks across includes).
        # We must expand includes fully and compile monolithically.
        # Use Cached Monolithic Compilation to solve performance issues for QS.
        # An Option Explicit placement error is already the IIS answer for this
        # page, so there is nothing a monolithic re-compile could improve.
        if getattr(gran_err, '_asp_no_fallback', False):
            raise

        def monolithic_parser(p):
            # Expands includes recursively and tracks dependencies
            exp_text, deps = expand_includes_with_deps(text, current_phys=p, docroot=docroot, current_virtual=current_virtual)
            exp_nodes = parse_asp_page(exp_text)
            units = []
            mono_code = mono_explicit = False
            for unit_lang, unit_nodes, is_server in split_units(exp_nodes):
                if unit_lang == 'jscript':
                    code = build_jscript_from_nodes(unit_nodes)
                    program = compile_jscript(code, current_virtual)
                else:
                    mono_code, mono_explicit = validate_option_explicit_placement(
                        unit_nodes, saw_code=mono_code,
                        saw_option_explicit=mono_explicit)
                    code = build_vbscript_from_nodes(unit_nodes)
                    program = Parser(code).parse_program()
                units.append(ScriptNode(code, 1, 1, program=program,
                                        language=unit_lang, server_block=is_server))
            # Return the units as one include-free node list, plus deps.
            return units, deps

        return get_cached_monolithic_nodes(path, monolithic_parser)


# Also swallow the line break that ends the block (and any indentation before
# it), so removing a server-side script block leaves no blank line behind.
_SERVER_SCRIPT_RE = re.compile(r"(?is)[ \t]*<script\b([^>]*)>(.*?)</script\s*>[ \t]*\r?\n?")


_LANGUAGE_ALIASES = {
    "vbscript": "vbscript", "vbs": "vbscript",
    "jscript": "jscript", "javascript": "jscript", "js": "jscript",
}

#: Attribute reader shared by directives and <script> tags.
_ATTR_RE = re.compile(r"""([A-Za-z_]+)\s*=\s*("([^"]*)"|'([^']*)'|([^\s>]+))""")


def normalize_language(name) -> str | None:
    """Map a LANGUAGE attribute value to an engine name ('vbscript'/'jscript')."""
    if not name:
        return None
    return _LANGUAGE_ALIASES.get(str(name).strip().lower())


def _split_server_scripts(text: str):
    """Pull `<SCRIPT RUNAT="Server">` blocks out of an ASP page.

    Classic ASP treats these as server-side code, NOT as markup. Returns the
    page text with each such block removed, plus the list of blocks in source
    order. A block carries its language (VBScript or JScript) and, for
    ``<script runat="server" src="...">``, the SRC path.

    A <script> WITHOUT runat=server is left untouched: that is ordinary
    client-side script and must reach the browser verbatim.
    """
    blocks: list[dict] = []

    def _repl(m):
        attrs = m.group(1) or ""
        body = m.group(2) or ""
        # RUNAT may be unquoted or single-quoted, and attribute order is free:
        # RUNAT=Server, runat='server' and RUNAT="SERVER" are all valid on IIS.
        if re.search(r"(?is)\brunat\s*=\s*(?:\"\s*server\s*\"|'\s*server\s*'|server\b)", attrs) is None:
            return m.group(0)
        seen = {}
        for am in _ATTR_RE.finditer(attrs):
            seen[am.group(1).lower()] = am.group(3) if am.group(3) is not None else (
                am.group(4) if am.group(4) is not None else am.group(5))
        # IIS requires an explicit LANGUAGE on a server-side script block:
        # <SCRIPT RUNAT="Server"> without LANGUAGE is a compile error there
        # (verified), so refuse it here rather than running it.
        if "language" not in seen:
            raise VBScriptCompilationError(
                "A server-side <SCRIPT RUNAT=\"Server\"> block requires a LANGUAGE attribute")
        language = normalize_language(seen.get("language"))
        if language is None:
            # An unknown language (e.g. PerlScript) is left in place rather
            # than silently mis-executed as VBScript.
            return m.group(0)
        src = seen.get("src")
        start_line = text.count("\n", 0, m.start()) + 1
        blocks.append({
            "code": body,
            "line": start_line,
            "language": language,
            "src": src.strip() if isinstance(src, str) else None,
            # How many <% %> blocks precede this one: the parser puts the node
            # back between them (see parse_asp_page).
            "at": text.count("<%", 0, m.start()),
        })
        return ""

    stripped = _SERVER_SCRIPT_RE.sub(_repl, text)
    return stripped, blocks


def _page_language(text: str) -> str | None:
    """Read LANGUAGE out of the page's <%@ ... %> directive, if present."""
    for m in re.finditer(r"<%@(.*?)%>", text, re.S):
        attrs = {}
        for am in _ATTR_RE.finditer(m.group(1)):
            value = am.group(3) if am.group(3) is not None else (
                am.group(4) if am.group(4) is not None else am.group(5))
            attrs[am.group(1).lower()] = value
        if "language" in attrs:
            return normalize_language(attrs["language"])
    return None


def parse_asp_page(text: str, page_language: str | None = None) -> List[object]:
    """Split an .asp page into HTML/Script/Expr nodes.

    Implements IIS quirk: whitespace-only lines between consecutive shorthand
    expression blocks do not emit CR/LF (and indentation on those blank lines are dropped).
    """
    # Server-side <SCRIPT RUNAT="Server"> blocks are code, not markup. They are
    # pulled out of the text here and put back where they stood once the inline
    # code is parsed: a block in the page's own language runs in document order
    # with that code, one in the other language runs before all of it - both
    # rules are IIS's, applied by order_units / the page runner.
    text, _server_scripts = _split_server_scripts(text)

    # The page directive's LANGUAGE decides how every inline <% %> block is
    # executed. An include inherits its includer's language; standalone pages
    # default to VBScript, as IIS does.
    page_language = _page_language(text) or page_language or "vbscript"

    nodes: List[object] = []
    #: nodes-list index for each <% %> block ordinal, where a server-side
    #: <script> that stood before that block has to be inserted.
    slots: dict = {}
    block_no = 0
    pos = 0
    line = 1
    col = 1
    prev_was_expr = False
    prev_was_code = False
    prev_was_directive = False
    while True:
        start = text.find('<%', pos)
        if start == -1:
            tail = text[pos:]
            if tail:
                nodes.append(HtmlNode(tail, line, col))
            break

        html = text[pos:start]
        # record start of html segment
        html_start_line = line
        html_start_col = col

        # advance line/col over html segment
        if html:
            for ch in html:
                if ch == '\n':
                    line += 1
                    col = 1
                else:
                    col += 1
        end = _find_asp_block_end(text, start)
        if end == -1:
            # Treat remainder as HTML
            nodes.append(HtmlNode(text[pos:], line, col))
            break

        # record start position of script block (after '<%')
        block_line = line
        block_col = col + 2

        code = text[start + 2:end]
        code_probe = code.lstrip(' \t\r\n')
        cur_is_expr = bool(code_probe.startswith('='))
        cur_is_directive = bool(code_probe.startswith('@'))

        if html:
            if (prev_was_code or prev_was_directive) and (cur_is_expr or (not cur_is_expr and not cur_is_directive)) and html.strip(' \t\r\n') == '':
                # Only whitespace between code blocks: drop any lines entirely.
                if ('\r' not in html) and ('\n' not in html):
                    # inline spaces: keep
                    nodes.append(HtmlNode(html, html_start_line, html_start_col))
                # else: drop
            else:
                nodes.append(HtmlNode(html, html_start_line, html_start_col))

        # Any server-side <script> that stood before this <% %> block goes in
        # here, ahead of the block's own node.
        slots[block_no] = len(nodes)

        if cur_is_directive:
            # ASP directive like: <%@ Language="VBScript" CODEPAGE=65001 LCID=1043 %>
            #
            # LCID and CODEPAGE are the page-level equivalents of Response.LCID
            # and Response.CodePage; the executor applies them before running
            # the page. LANGUAGE selects the script engine for inline blocks.
            _lcid = _codepage = None
            _lang = None
            for _name, _raw in [
                    (m.group(1), m.group(2))
                    for m in _DIRECTIVE_ATTR_RE.finditer(code_probe[1:])]:
                _key = _name.upper()
                _val = str(_raw).strip().strip('"\'')
                if _key == "LANGUAGE":
                    _lang = normalize_language(_val) or _val.lower()
                    continue
                if _key not in ('LCID', 'CODEPAGE'):
                    continue
                if not _val.isdigit():
                    continue
                if _key == 'LCID':
                    _lcid = int(_val)
                else:
                    _codepage = int(_val)
            if _lcid is not None or _codepage is not None or _lang is not None:
                nodes.append(DirectiveNode(_lcid, _codepage, block_line, block_col,
                                           language=_lang))
            prev_was_expr = False
            prev_was_code = False
            prev_was_directive = True
        elif cur_is_expr:
            expr_src = code_probe[1:].strip()
            if expr_src == '':
                # IIS rejects an empty output expression (<%= %>) as a syntax
                # error rather than emitting nothing.
                from .vb_errors import VBScriptCompilationError
                raise VBScriptCompilationError(
                    f"Expected expression in <%= %> at line {block_line}")
            nodes.append(ExprNode(expr_src, block_line, block_col, page_language))
            prev_was_expr = True
            prev_was_code = True
            prev_was_directive = False
        else:
            nodes.append(ScriptNode(code, block_line, block_col, language=page_language))
            prev_was_expr = False
            prev_was_code = True
            prev_was_directive = False

        # advance line/col over full block including '<%' .. '%>'
        raw_block = text[start:end + 2]
        for ch in raw_block:
            if ch == '\n':
                line += 1
                col = 1
            else:
                col += 1

        pos = end + 2
        block_no += 1

    # Server-side SCRIPT blocks were taken out of the text before it was
    # parsed, so put each one back where it stood, using the ordinal of the
    # <% %> block it preceded ("at"): a block in the page's own language then
    # runs in document order with the inline code (IIS model), and a block in
    # the other language is hoisted and run first by order_units / pre_run.
    slots[block_no] = len(nodes)
    pending = []
    for block in _server_scripts:
        if not (block["code"].strip() or block.get("src")):
            continue
        pending.append((int(block.get("at", len(nodes)) or 0),
                        ScriptNode(block["code"], block["line"], 1,
                                   language=block["language"],
                                   src=block.get("src"),
                                   server_block=True)))
    # Reverse document order, so blocks sharing a slot keep their order.
    for at, node in reversed(pending):
        nodes.insert(slots.get(at, len(nodes)), node)
    return nodes


def exec_asp_nodes(nodes, interpreter):
    """Execute parsed ASP nodes.

    A page whose blocks all use the page's own language is compiled into a
    single script unit (that is what makes ``<% If x Then %> ... <% End If %>``
    spanning several blocks work).  A page that mixes languages - inline
    VBScript plus a ``<script runat="server" language="JScript">`` block, or a
    JScript page with a VBScript block - runs one unit per language.  All the
    definitions are hoisted first; then the blocks in the *other* language run,
    then the page's own script (inline code and own-language blocks in document
    order) - the order IIS uses, see :func:`order_units`.
    """
    units = split_units(nodes)
    if len(units) == 1 and units[0][0] == 'vbscript':
        prog, vbs_src = compile_asp_nodes_cached(nodes)
        exec_vbscript_program(prog, interpreter, vbs_src=vbs_src)
        return

    script_path = _current_script_path(interpreter)
    prehoist_units(units, interpreter, script_path)

    for lang, unit_nodes, _is_server in order_units(units):
        if lang == 'jscript':
            host = get_js_host(interpreter)
            code, line_map = build_jscript_unit(unit_nodes)
            program = compile_jscript(code, script_path, line_map)
            start_line = _unit_start_line(unit_nodes)
            host.run_unit(code, script_path, start_line, program, line_map=line_map)
        else:
            prog, src = compile_asp_nodes_cached(unit_nodes)
            exec_vbscript_program(prog, interpreter, vbs_src=src)


def order_units(units):
    """Order compilation units the way IIS executes them.

    ``<script runat="server">`` blocks written in another language than the
    page's run before the page's own script, wherever they sit in the file;
    the page's own script (inline code plus its own-language server blocks)
    keeps document order.  Reported as item 10 of the IIS comparison in
    PR #30: a page that sets ``var jv = 11`` in a JScript block and reads it
    from VBScript sees 11, not Empty.
    """
    page_lang = 'vbscript'
    for lang, _nodes, is_server in units:
        if not is_server:
            page_lang = lang
            break
    else:
        if units:
            page_lang = units[0][0]

    foreign = [u for u in units if u[2] and u[0] != page_lang]
    if not foreign:
        return units
    return foreign + [u for u in units if not (u[2] and u[0] != page_lang)]


def _current_script_path(interpreter) -> str:
    try:
        path = getattr(interpreter, '_current_asp_path', None)
        if path:
            return str(path)
        resp = getattr(getattr(interpreter, 'ctx', None), 'Response', None)
        return str(getattr(resp, '_current_path', '') or '')
    except Exception:
        return ''


def get_js_host(interpreter):
    """The per-request JScript host for this interpreter."""
    from .jsscript.asp_host import get_host
    return get_host(interpreter.ctx, interpreter)


def _unit_start_line(unit_nodes) -> int:
    """First line of real code in a unit (directives carry no code of their own)."""
    for n in unit_nodes:
        if not isinstance(n, DirectiveNode):
            return int(getattr(n, 'start_line', 1) or 1)
    return int(getattr(unit_nodes[0], 'start_line', 1) or 1) if unit_nodes else 1


def prehoist_units(units, interpreter, script_path: str) -> None:
    """Make server-block definitions visible before any inline code runs."""
    for lang, unit_nodes, is_server in units:
        if not is_server:
            continue
        if lang == 'jscript':
            host = get_js_host(interpreter)
            code, line_map = build_jscript_unit(unit_nodes)
            try:
                host.prehoist(code, script_path, _unit_start_line(unit_nodes),
                              line_map=line_map)
            except Exception:
                # A syntax error is reported when the unit itself runs.
                pass
            host.publish_globals()
        else:
            try:
                prog, _src = compile_asp_nodes_cached(unit_nodes)
            except Exception:
                continue
            defs = []
            interpreter._collect_proc_defs(prog, defs)
            for stmt in defs:
                if isinstance(stmt, (ClassDef, SubDef, FuncDef)):
                    interpreter.exec_stmt(stmt)


def page_language_of(nodes, fallback: str = "vbscript") -> str:
    """The engine of the page's own script.

    Inline ``<% %>`` blocks and ``<%= %>`` expressions are compiled in the
    page's language; a ``<script runat="server" language="...">`` block carries
    its own, so it must never be used to infer the page's (a page that opens
    with a JScript block is still a VBScript page).  Empty blocks are ignored:
    a ``<%@ LANGUAGE=JScript %>`` page compiles the whitespace in front of the
    directive into an empty VBScript node, which says nothing about the page.
    """
    def has_code(n):
        code = getattr(n, 'code', None)
        if code is not None:
            return bool(code.strip())
        return bool(getattr(n, 'expr', '') or '')

    for n in nodes:
        if isinstance(n, (ScriptNode, ExprNode)) and not getattr(n, 'server_block', False) \
                and has_code(n):
            return n.language or fallback
    for n in nodes:
        if isinstance(n, (ScriptNode, ExprNode)) and has_code(n):
            return n.language or fallback
    return fallback


def split_units(nodes):
    """Group ASP nodes into per-language compilation units.

    Returns ``[(language, [nodes], is_server_block), ...]``. The page's own
    language owns the inline blocks, the literal HTML and the ``<%= %>``
    expressions; blocks written in another language (or in a
    ``<script runat="server">`` tag) form their own units at their position.
    """
    default_lang = page_language_of(nodes)

    units = []
    current = None

    def flush():
        nonlocal current
        if current is not None:
            units.append((default_lang, current, False))
            current = None

    for n in nodes:
        if isinstance(n, ScriptNode) and (n.language != default_lang or n.server_block):
            flush()
            units.append((n.language, [n], bool(n.server_block)))
            continue
        if current is None:
            current = []
        current.append(n)
    flush()
    return units


_JS_ESCAPES = {
    '\\': '\\\\', '"': '\\"', '\n': '\\n', '\r': '\\r', '\t': '\\t',
    '\b': '\\b', '\f': '\\f',
}


def _js_str_literal(text: str) -> str:
    out = ['"']
    for ch in text:
        esc = _JS_ESCAPES.get(ch)
        if esc is not None:
            out.append(esc)
        elif ord(ch) < 0x20:
            out.append('\\u%04x' % ord(ch))
        else:
            out.append(ch)
    out.append('"')
    return ''.join(out)


def build_jscript_unit(nodes):
    """Compile an ASP unit into JScript source plus a source-line map.

    Returns ``(code, line_map)`` where ``line_map[i]`` is the line in the .asp
    file that generated code line ``i + 1`` came from. The engine has no idea
    which original line it is running, so the map is what lets a runtime error
    report "/page.asp, line 12" the way IIS does instead of pointing into the
    generated source.
    """
    out_lines = []
    line_map = []

    def emit(code, src_line):
        out_lines.append(code)
        line_map.append(int(src_line or 1))

    for n in nodes:
        if isinstance(n, DirectiveNode):
            if n.lcid is not None:
                emit("Response.LCID = %d;" % n.lcid, n.start_line)
            if n.codepage is not None:
                emit("Response.CodePage = %d;" % n.codepage, n.start_line)
            continue
        if isinstance(n, ScriptNode):
            if not n.code:
                continue
            # A block keeps its own line structure, so each of its lines maps
            # straight onto a line of the page.
            for offset, line in enumerate(n.code.split("\n")):
                emit(line, int(n.start_line or 1) + offset)
            continue
        if isinstance(n, ExprNode):
            if n.expr:
                emit("Response.Write(%s);" % n.expr, n.start_line)
            continue
        if isinstance(n, HtmlNode):
            text = n.text
            if not text:
                continue
            # Keep literals modest: a 1 MB page would otherwise become a single
            # giant string constant.
            for i in range(0, len(text), 4000):
                emit("Response.Write(%s);" % _js_str_literal(text[i:i + 4000]),
                     n.start_line)
            continue
        raise Exception("Unknown ASP node")
    return "\n".join(out_lines) + "\n", line_map


def build_jscript_from_nodes(nodes) -> str:
    """Compile an ASP unit into JScript source, HTML included."""
    return build_jscript_unit(nodes)[0]


def compile_jscript(code: str, filename: str = "", line_map=None):
    """Parse a JScript unit, reporting failures as ASP compile errors."""
    from .jsscript.asp_host import parse_cached
    from .jsscript.asp_bridge import compilation_error_from_js
    from .jsscript.values import JSParseError
    try:
        program = parse_cached(code, filename or "<asp page>")
    except JSParseError as exc:
        line = 1
        m = re.search(r"line (\d+)", str(exc))
        if line_map and m:
            rel = int(m.group(1))
            if 1 <= rel <= len(line_map):
                line = line_map[rel - 1]
        raise compilation_error_from_js(exc, filename, line, code) from None
    return program


def _load_script_src(node: ScriptNode, page_path: str, docroot: str, current_virtual: str):
    """Resolve and read ``<script runat="server" src="...">`` content."""
    src = (node.src or "").strip()
    if not src:
        return
    rel = src.replace('\\', '/')
    phys = None
    if rel.startswith('/'):
        if docroot:
            phys = os.path.normpath(os.path.join(docroot, rel.lstrip('/')))
    else:
        base = os.path.dirname(page_path) if page_path else docroot
        if base:
            phys = os.path.normpath(os.path.join(base, rel))
    if not phys or not os.path.isfile(phys):
        raise VBScriptCompilationError(
            "Server-side script file not found: %s (in %s)" % (src, current_virtual or page_path))
    node.code = _read_text_best_effort(phys)
    node.src_path = phys


def _misplaced_option_explicit(node, stmt=None):
    err = VBScriptRuntimeError("Statement expected")
    # The granular page compiler must not retry this monolithically: the answer
    # is already the one IIS gives.
    setattr(err, '_asp_no_fallback', True)
    return _locate_option_explicit(err, node, stmt)


def _locate_option_explicit(err, node, stmt=None):
    """Point ``err`` at the offending ``Option Explicit`` line."""
    try:
        line = int(getattr(node, 'start_line', 1) or 1)
        col = int(getattr(node, 'start_col', 1) or 1)
    except Exception:
        line, col = 1, 1
    pos = getattr(stmt, '_pos', None)
    code = getattr(node, 'code', '') or ''
    if isinstance(pos, int) and 0 <= pos <= len(code):
        line += code.count('\n', 0, pos)
        col = pos - (code.rfind('\n', 0, pos) + 1) + 1
    setattr(err, 'asp_start_line', line)
    setattr(err, 'asp_start_col', col)
    if not getattr(err, 'asp_source_block', None):
        setattr(err, 'asp_source_block', code)
    return err


def validate_option_explicit_placement(nodes, *, saw_code=False,
                                       saw_option_explicit=False):
    """IIS rejects ``Option Explicit`` unless it is the first statement.

    A page is compiled block by block (``flush_block_granular``), but on IIS
    the rule is page-wide: `Option Explicit` in the second <% %> block, after
    a `<%= %>`, or after any earlier statement is a compilation error
    ("Statement expected"). ``saw_code``/``saw_option_explicit`` carry the
    state from the units compiled before this one.

    Returns the updated ``(saw_code, saw_option_explicit)`` pair.
    """
    for n in nodes:
        if isinstance(n, ExprNode) and n.expr:
            saw_code = True
            continue
        if not isinstance(n, ScriptNode) or not n.code:
            continue
        try:
            prog_local = Parser(n.code).parse_program()
        except Exception:
            # Let the full compilation path raise the parse error.
            prog_local = []
        opt_idx = [i for i, s in enumerate(prog_local)
                   if isinstance(s, OptionExplicitStmt)]
        if opt_idx:
            if saw_code or saw_option_explicit:
                raise _misplaced_option_explicit(n, prog_local[opt_idx[0]])
            if len(opt_idx) != 1 or opt_idx[0] != 0:
                raise _misplaced_option_explicit(n, prog_local[opt_idx[0]])
            saw_option_explicit = True
            if len(prog_local) > 1:
                saw_code = True
        elif prog_local:
            saw_code = True
    return saw_code, saw_option_explicit


def compile_asp_nodes(nodes) -> tuple[list[object], str]:
    """Compile an ASP unit to a VBScript AST program.

    This is the expensive part (build VBScript source, parse to AST, and perform
    IIS-like Option Explicit placement validation). It's safe to cache.
    JScript blocks are not part of the VBScript unit and are ignored here.
    """
    nodes = [n for n in nodes
             if not (isinstance(n, (ScriptNode, ExprNode))
                     and getattr(n, 'language', 'vbscript') == 'jscript')]

    # Validate Option Explicit placement (IIS-like): it must appear before any
    # other VBScript statements or <%= %> blocks in the page/unit.
    validate_option_explicit_placement(nodes)

    vbs_src = build_vbscript_from_nodes(nodes)
    try:
        prog = Parser(vbs_src).parse_program()
    except (ParseError, VBScriptCompilationError) as e:
        # Ensure we have position info attached so _attach_location can use it
        if not hasattr(e, 'vbs_pos'):
            m = re.search(r"position\s+(\d+)", str(e))
            if m:
                try:
                    setattr(e, 'vbs_pos', int(m.group(1)))
                except ValueError:
                    pass

        # Attach source context (line, col, snippet) to the exception
        _attach_location(e, None, 1, 1, vbs_src)
        raise
    return prog, vbs_src


def exec_vbscript_program(prog, interpreter, *, vbs_src: str = ""):
    """Execute a pre-parsed VBScript program for an ASP unit."""

    prev_option_explicit = getattr(interpreter, 'option_explicit', False)
    prev_on_error = getattr(interpreter, 'on_error_resume_next', False)
    try:
        try:
            interpreter._current_vbs_src = vbs_src
            interpreter._current_asp_path = getattr(getattr(interpreter, 'ctx', None), 'response', None)
            if interpreter._current_asp_path is not None:
                interpreter._current_asp_path = getattr(interpreter._current_asp_path, '_current_path', '')
        except Exception:
            pass
        # Each Server.Execute'd ASP is its own compilation unit in IIS.
        interpreter.option_explicit = False
        interpreter.on_error_resume_next = False

        # Compile-time: OPTION EXPLICIT affects the whole unit.
        for s in prog:
            if isinstance(s, OptionExplicitStmt):
                interpreter.exec_stmt(s)
                break

        # If enabled, predeclare all Dim'd variables so use-before-Dim works.
        if getattr(interpreter, 'option_explicit', False):
            decls = []
            interpreter._collect_dim_decls(prog, decls)
            interpreter._predeclare_dim_decls(interpreter.env, decls)

        defs = []
        interpreter._collect_proc_defs(prog, defs)
        for s in defs:
            if isinstance(s, (ClassDef, SubDef, FuncDef)):
                interpreter.exec_stmt(s)
        for s in prog:
            if isinstance(s, OptionExplicitStmt):
                continue
            if not isinstance(s, (ClassDef, SubDef, FuncDef)):
                interpreter.exec_stmt(s)
    except Exception as e:
        _attach_location(e, interpreter, 1, 1, vbs_src)
        raise
    finally:
        try:
            interpreter.option_explicit = prev_option_explicit
        except Exception:
            pass
        try:
            interpreter.on_error_resume_next = prev_on_error
        except Exception:
            pass


def build_vbscript_from_nodes(nodes) -> str:
    def _vb_str_literal(s: str) -> str:
        return '"' + s.replace('"', '""') + '"'

    out_lines = []
    directive_lines = []
    for n in nodes:
        if isinstance(n, DirectiveNode):
            # Emitted as ordinary assignments, but injected after any leading
            # Option Explicit (which must remain the first statement).
            if n.lcid is not None:
                directive_lines.append("Response.LCID = %d" % n.lcid)
            if n.codepage is not None:
                directive_lines.append("Response.CodePage = %d" % n.codepage)
            continue
        if isinstance(n, ScriptNode):
            if n.code:
                out_lines.append(n.code)
            continue
        if isinstance(n, ExprNode):
            if n.expr:
                out_lines.append(f"Response.Write ({n.expr})")
            continue
        if isinstance(n, HtmlNode):
            if not n.text:
                continue
            # Preserve original newline style (\r\n vs \n vs \r).
            t = n.text
            i = 0
            expr_parts = []
            while i < len(t):
                # Find next newline char
                j = i
                while j < len(t) and t[j] not in ('\r', '\n'):
                    j += 1
                chunk = t[i:j]
                if chunk:
                    expr_parts.append(_vb_str_literal(chunk))
                if j >= len(t):
                    break
                # Emit newline token
                if t[j] == '\r':
                    if j + 1 < len(t) and t[j + 1] == '\n':
                        expr_parts.append("Chr(13)")
                        expr_parts.append("Chr(10)")
                        j += 2
                    else:
                        expr_parts.append("Chr(13)")
                        j += 1
                else:
                    expr_parts.append("Chr(10)")
                    j += 1
                i = j
            if expr_parts:
                # Avoid extremely deep concat ASTs which can hit Python recursion limits
                # on large HTML pages; emit multiple Response.Write statements instead.
                max_parts = 200
                for i in range(0, len(expr_parts), max_parts):
                    chunk = expr_parts[i:i + max_parts]
                    out_lines.append("Response.Write " + " & ".join(chunk))
            continue
        raise Exception("Unknown ASP node")

    if directive_lines:
        insert_at = 0
        for idx, line in enumerate(out_lines):
            stripped = line.strip().lower()
            if stripped.startswith('option explicit'):
                # An out_lines entry is a whole <% %> block, so the directives
                # have to land inside it - on the line right after
                # Option Explicit - rather than after the entire block.
                # Appending them at the end of the block would delay
                # Response.CodePage until the page had already produced output,
                # and would shift every compile-error line number by one.
                block_lines = line.split('\n')
                first_code = next(
                    (j for j, bl in enumerate(block_lines) if bl.strip()), 0)
                # Splitting and re-joining on '\n' is lossless, so the line
                # count of the generated source is unchanged.
                out_lines[idx:idx + 1] = [
                    '\n'.join(block_lines[:first_code + 1]),
                    '\n'.join(block_lines[first_code + 1:]),
                ]
                insert_at = idx + 1
                break
            if stripped:
                break
        out_lines[insert_at:insert_at] = directive_lines

    return "\n".join(out_lines) + "\n"


def _attach_location(exc: Exception, interpreter, start_line: int, start_col: int, src: str, file_path: str | None = None):
    # Best-effort location info; stored on the exception object.
    if hasattr(exc, 'asp_location_attached'):
        return
    setattr(exc, 'asp_location_attached', True)

    # An error that already knows where it came from (the JScript engine maps
    # its own line/column onto the page) must not be overwritten by the
    # VBScript block heuristic below.
    if getattr(exc, 'asp_start_line', None) is not None and getattr(exc, 'asp_file', None):
        return

    # Prefer the interpreter's current ASP context if available, since
    # errors inside procedures will have updated _current_asp_path/line
    # to the procedure's definition location.
    interp_file = getattr(interpreter, '_current_asp_path', None) if interpreter else None
    interp_line = getattr(interpreter, '_current_asp_line', None) if interpreter else None
    interp_src = getattr(interpreter, '_current_vbs_src', None) if interpreter else None

    # Use interpreter context when it points to a different file than the
    # caller-supplied file_path.  This happens when an error originates
    # inside a procedure defined in an included file.
    eff_file = file_path
    eff_start_line = int(start_line)
    eff_src = src
    if interp_file and interp_line is not None and interp_src is not None:
        # Always prefer the interpreter's tracked context — it reflects
        # the file/block that was actually executing when the error hit.
        eff_file = str(interp_file)
        eff_start_line = int(interp_line)
        eff_src = str(interp_src)

    if eff_file:
        setattr(exc, 'asp_file', eff_file)

    pos = getattr(exc, 'vbs_pos', None)
    if pos is not None and isinstance(eff_src, str) and len(eff_src) > 0:
        try:
            pos = int(pos)
            if 0 <= pos <= len(eff_src):
                rel_line = eff_src.count('\n', 0, pos) + 1
                last_nl = eff_src.rfind('\n', 0, pos)
                rel_col = pos + 1 if last_nl == -1 else pos - last_nl
                line_start = 0 if last_nl == -1 else last_nl + 1
                line_end = eff_src.find('\n', pos)
                if line_end == -1:
                    line_end = len(eff_src)
                src_line = eff_src[line_start:line_end]
                abs_line = eff_start_line + rel_line - 1
                if rel_line == 1:
                    abs_col = int(start_col) + rel_col - 1
                else:
                    abs_col = rel_col
                setattr(exc, 'asp_start_line', int(abs_line))
                setattr(exc, 'asp_start_col', int(abs_col))
                setattr(exc, 'asp_source_block', src_line)
                return
        except (ValueError, TypeError):
            pass

    # Fallback: use the effective start line and try to extract a
    # meaningful source line from the VBScript block.
    setattr(exc, 'asp_start_line', eff_start_line)
    setattr(exc, 'asp_start_col', int(start_col))
    if isinstance(eff_src, str) and eff_src:
        lines = eff_src.splitlines()
        # Use first non-empty line as the source context
        src_line = lines[0] if lines else eff_src
        for ln in lines:
            if ln.strip():
                src_line = ln
                break
        setattr(exc, 'asp_source_block', src_line)
    else:
        setattr(exc, 'asp_source_block', str(eff_src) if eff_src else '')

