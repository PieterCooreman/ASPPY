"""ASPPY.guide - reach the bundled documentation from the command line.

ASPPY is newer than every LLM's training cut-off, so no model knows anything
about it out of the box. Installing the package cannot change that: knowledge
only reaches a model as text in its context window. This command exists to make
that one step trivial.

    asppy-guide                      print developers.md to stdout
    asppy-guide | clip               copy it, ready to paste into a chat
    asppy-guide --list               list bundled docs and the pages on asppy.org
    asppy-guide --open prompt-builder    open a prompt builder on asppy.org
    asppy-guide --path               print the folder holding the docs

Point an AI agent at the output of a bare ``asppy-guide`` before asking it to
write any ASP, and it will have the full picture: object model, conventions,
gotchas and idioms. That reliably cuts development time and improves code
quality, even with free models.

For chat assistants that cannot read your disk (Gemini, ChatGPT in a browser),
pipe the output into your clipboard and paste it, or use the prompt builders,
which generate a complete ready-to-send prompt for you.
"""
from __future__ import annotations

import argparse
import sys
import webbrowser
from pathlib import Path

GUIDES_DIR = Path(__file__).resolve().parent / "guides"

# The document an AI agent should read first, and what a bare invocation prints.
DEFAULT_DOC = "developers.md"

# Markdown that ships inside the package, so an agent can read it offline.
DESCRIPTIONS = {
    "developers.md": "START HERE for AI agents - conventions, object model, gotchas",
    "README.md": "project overview, installation, feature matrix",
}

# The HTML documentation and the prompt builders live on asppy.org.
SITE = "https://asppy.org"
ONLINE = {
    "docs": (f"{SITE}/docs/", "documentation home page"),
    "prompt-builder": (f"{SITE}/docs/prompt-builder/", "build a prompt for classic MVC-style ASPPY apps"),
    "prompt-builder-spa": (f"{SITE}/docs/prompt-builder-spa/", "build a prompt for React front-end + ASPPY back-end"),
    "specifications": (f"{SITE}/docs/specifications/", "supported VBScript surface, 60 locales, exact semantics"),
    "cli": (f"{SITE}/docs/cli/", "asppy / asppy-render / asppy-check reference"),
    "classic-asp": (f"{SITE}/docs/classic-asp/", "Response, Request, Server, Session and COM objects"),
    "database": (f"{SITE}/docs/database/", "ADODB, SQLite, Access, Excel, ODBC, PostgreSQL"),
    "iis-setup": (f"{SITE}/docs/iis-setup/", "running ASPPY behind IIS"),
    "python": (f"{SITE}/docs/python/", "calling Python from VBScript"),
    "json": (f"{SITE}/docs/json/", "JSON encode/decode helpers"),
    "crypto": (f"{SITE}/docs/crypto/", "bcrypt password hashing"),
    "pdf": (f"{SITE}/docs/pdf/", "PDF generation"),
    "image": (f"{SITE}/docs/image/", "image processing"),
    "zip": (f"{SITE}/docs/zip/", "ZIP archives"),
    "mail": (f"{SITE}/docs/mail/", "reading mail over POP3 / IMAP"),
    "sample-apps": (f"{SITE}/docs/sample-apps/", "worked example applications"),
    "vbscript-deprecation": (f"{SITE}/docs/vbscript-deprecation/", "why ASPPY exists"),
}


def available() -> dict[str, Path]:
    """Map lookup name -> file, for every document that shipped."""
    found: dict[str, Path] = {}
    if GUIDES_DIR.is_dir():
        for p in sorted(GUIDES_DIR.iterdir()):
            if p.is_file():
                found[p.name] = p
    return found


def resolve(name: str) -> Path | None:
    """Find a bundled document by full name or by stem, case-insensitively."""
    docs = available()
    for key, path in docs.items():
        if name.lower() in (key.lower(), Path(key).stem.lower()):
            return path
    return None


def resolve_online(name: str) -> str | None:
    """Find an asppy.org page by name; 'spa' or 'spec' are enough."""
    key = Path(name.lower()).stem.replace("_", "-")
    if key in ONLINE:
        return ONLINE[key][0]
    hits = [k for k in ONLINE if key in k]
    return ONLINE[hits[0]][0] if len(hits) == 1 else None


def do_list() -> int:
    docs = available()
    print(f"Bundled with ASPPY  ({GUIDES_DIR})")
    print("Markdown - print with 'asppy-guide NAME':")
    for name, path in docs.items():
        kb = path.stat().st_size / 1024
        print(f"  {Path(name).stem:<22} {kb:>6.1f} KB  {DESCRIPTIONS.get(name, '')}")
    print(f"\nOnline at {SITE} - open with 'asppy-guide --open NAME':")
    for name, (_url, desc) in ONLINE.items():
        print(f"  {name:<22}  {desc}")
    print("\nTip: 'asppy-guide' with no arguments prints developers.md, which is "
          "\n     what an AI agent should read before writing any ASP.")
    return 0


def main(argv=None) -> int:
    from ASPPY import __version__

    ap = argparse.ArgumentParser(
        prog="asppy-guide",
        description="Print the agent brief bundled with ASPPY, or open the docs on asppy.org. "
                    "With no arguments, prints developers.md - the document to "
                    "give an AI agent before it writes any ASP code.",
        epilog="examples:  asppy-guide | clip     "
               "asppy-guide --open prompt-builder     asppy-guide --list")
    ap.add_argument("name", nargs="?",
                    help="document to print (default: developers.md). Accepts "
                         "a short name, e.g. 'specifications' or 'cli'.")
    ap.add_argument("-l", "--list", action="store_true",
                    help="list the bundled documents and the pages on asppy.org")
    ap.add_argument("-o", "--open", metavar="NAME", dest="open_name",
                    help="open documentation page NAME on asppy.org in your browser")
    ap.add_argument("-p", "--path", action="store_true",
                    help="print the path of the document (or of the guides "
                         "folder, if no name is given) instead of its contents")
    ap.add_argument("-V", "--version", action="version",
                    version=f"ASPPY {__version__}")
    args = ap.parse_args(argv)

    if args.list:
        return do_list()

    if args.open_name:
        url = resolve_online(args.open_name)
        if url is None:
            print(f"asppy-guide: no page matching {args.open_name!r}. "
                  f"Try 'asppy-guide --list'.", file=sys.stderr)
            return 2
        webbrowser.open(url)
        print(f"opened {url} in your browser")
        return 0

    if args.path and not args.name:
        print(GUIDES_DIR)
        return 0

    target = resolve(args.name or DEFAULT_DOC)
    if target is None:
        print(f"asppy-guide: no document matching {args.name!r}. "
              f"Try 'asppy-guide --list'.", file=sys.stderr)
        return 2

    if args.path:
        print(target)
        return 0

    # Write bytes so the output pipes cleanly into a file or the clipboard
    # without Windows console encoding mangling non-ASCII characters.
    sys.stdout.buffer.write(target.read_bytes())
    sys.stdout.buffer.flush()
    return 0


if __name__ == "__main__":
    sys.exit(main())
