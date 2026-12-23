<p align="center">
  <a href="https://github.com/PieterCooreman/ASPPY">
    <img src="https://raw.githubusercontent.com/PieterCooreman/ASPPY/main/docs/brand/asppy-banner.png" alt="ASPPY. Classic ASP. Modern runtime." width="100%" />
  </a>
</p>

<p align="center">
  <a href="https://pypi.org/project/asppy/"><img alt="PyPI" src="https://img.shields.io/pypi/v/asppy?style=flat-square&label=pypi&labelColor=0B0F17&color=FFB224" /></a>
  <img alt="Python 3.9+" src="https://img.shields.io/badge/python-3.9%2B-FFB224?style=flat-square&labelColor=0B0F17" />
  <img alt="Windows, Linux, macOS" src="https://img.shields.io/badge/runs%20on-Windows%20%C2%B7%20Linux%20%C2%B7%20macOS-FF6B2C?style=flat-square&labelColor=0B0F17" />
  <a href="https://github.com/PieterCooreman/ASPPY/blob/main/LICENSE"><img alt="MIT licence" src="https://img.shields.io/badge/licence-MIT-EDE8DD?style=flat-square&labelColor=0B0F17" /></a>
</p>

<p align="center">
  <a href="#get-started"><strong>Get started</strong></a> &nbsp;·&nbsp;
  <a href="#why-asppy"><strong>Why ASPPY</strong></a> &nbsp;·&nbsp;
  <a href="#built-with-asppy"><strong>Showcase</strong></a> &nbsp;·&nbsp;
  <a href="https://asppy.org/docs/"><strong>Docs</strong></a> &nbsp;·&nbsp;
  <a href="https://asppy.org/"><strong>asppy.org</strong></a>
</p>

# Your Classic ASP. Running anywhere Python runs.

ASPPY is a Classic ASP runtime written in Python - VBScript **and** JScript. It runs your existing `.asp` pages on Windows, Linux and macOS, without IIS. It implements the full Classic ASP object model (`Request`, `Response`, `Session`, `Application`, `Server`) and broad VBScript built-in coverage, so most legacy applications simply work.

ASPPY is not a framework on paper. It runs **production websites today** and serves real users every day. [See them below.](#built-with-asppy)

> **In numbers:** under 900 KB of readable Python · 60 locales · Python 3.9+ · 1 vCPU and 512 MB RAM is enough · MIT licence

---

## Get started

**You need** Python 3.9 or newer on every machine that runs ASPPY, the server included. Get it from [python.org/downloads](https://www.python.org/downloads/).

```bash
pip install "asppy[all]"          # runtime + all extras (pdf, image, crypto, odbc, xml)
asppy-new myapp                   # starter app: routing, SQLite and views wired up
asppy 127.0.0.1 8080 myapp        # serve it on http://localhost:8080
```

That is the whole setup. No build step, no IIS, no Windows Server licence.

**Already have `.asp` files?** Serve the folder directly with `asppy localhost 8080 www`, or `asppy localhost 8080 .` from inside the folder. A `start.bat` with that line works for double-click start. `asppy` defaults to `0.0.0.0 8080 web`; pass `::` as host for IPv6. On Windows, a source checkout also has a clickable `start_www.bat`.

<details>
<summary><strong>Minimal install and optional extras</strong></summary>

<br />

`pip install asppy` installs the runtime with zero third-party dependencies, and SQLite works out of the box. Skipped extras break nothing: the feature that needs one raises an error that names the package to install.

| Extra | Installs | Enables |
|---|---|---|
| `pdf` | `pip install "asppy[pdf]"` | PDF generation (`fpdf2`) |
| `image` | `pip install "asppy[image]"` | Image resize, crop, filter and watermark (`pillow`) |
| `crypto` | `pip install "asppy[crypto]"` | bcrypt password hashing (`bcrypt`) |
| `odbc` | `pip install "asppy[odbc]"` | ADODB via ODBC: Access, Excel, SQL Server, PostgreSQL, MySQL (`pyodbc`) |
| `xml` | `pip install "asppy[xml]"` | MSXML XPath 1.0, XSLT, CDATA (`lxml`, `certifi`) |

From source: `git clone https://github.com/PieterCooreman/ASPPY.git && cd ASPPY && pip install -e ".[all]"`.

</details>

### Five commands

| Command | What it does |
|---|---|
| `asppy-new myapp` | New app from the MVC starter. **Start here.** |
| `asppy [host] [port] [docroot]` | Serve `.asp` pages over HTTP |
| `asppy-render PAGE.asp` | Render one page offline for diffing or CI, e.g. `asppy-render www/default.asp --query "id=42" --show-headers` |
| `asppy-check FOLDER` | Render every `.asp` page and report failures (exits 1, CI friendly) |
| `asppy-guide` | Developer and agent brief; `--list` shows the docs on asppy.org |

Every command also works as a module: `python -m ASPPY 0.0.0.0 8080 www`.

> No `.asp` files yet? The repo (not the PyPI package) ships `www_starter/` (MVC scaffold), `www/` (minimal welcome page) and `www_test/` (34-page conformance suite).

---

## Why ASPPY

Classic ASP applications hold decades of business logic. Rewriting them is expensive and risky. ASPPY lets you **keep your existing `.asp` files** and serve them from a lightweight Python HTTP server. No COM, no Windows dependency, no IIS licence.

### Radically simple. By design.

| Principle | What it means for you |
|---|---|
| **No build step. Ever.** | No `npm install`, no bundlers, no transpilers, no `.ps1` setup scripts. Edit an `.asp` file, refresh, and it is live. **Deployment is a file copy.** |
| **Under 900 KB, and readable** | Not 900 MB. **KB.** 40 plain Python files plus one generated locale table (about 195 KB zipped). No black box: if you want to know how something works, read the source. All of it fits in your head. |
| **Compiled, not interpreted line by line** | Python compiles to bytecode before execution, so your pages are not re-scanned as raw text on every hit. |
| **Cached automatically** | Each page is parsed and compiled **once**, then served from memory. Edit any `.asp` file, includes too, and ASPPY recompiles on the next request. Nothing to configure, no restart, no cache-busting. |
| **Throughput on par with IIS** | Comparable to Classic ASP under IIS. On Linux, where Python typically runs 10 to 30% faster than on Windows, ASPPY pulls ahead. |
| **No giant executables** | No multi-hundred-MB installers, no self-contained EXE blobs, no Docker images to babysit. Python and a folder of source files. |
| **Runs on a nano VPS** | **512 MB RAM and 1 vCPU** serve production traffic. Hosting costs in single-digit euros per month. |

---

## Built for AI-assisted development

The entire runtime is a **readable codebase of under 900 KB**. Any modern LLM can read and understand it in minutes, from free models to Opus, Fable, Gemini, GPT, Kimi, GLM and DeepSeek. No million-line framework to guess about, and no hidden magic for the model to hallucinate around. That makes ASPPY a natural partner for **Claude Code, OpenCode, Codex, Cursor, GitHub Copilot** and friends.

For experienced ASP developers this is a genuinely good moment. The skills you built over decades now pair with the most capable development tools ever made. Describe the app you want, point your agent at ASPPY, and build new web apps or re-create existing ASP/VBScript applications in an afternoon instead of weeks.

### Brief your agent first

ASPPY is newer than every model's training cut-off, so **no LLM knows it out of the box**. Knowledge only reaches a model as text in its context window, so the docs travel inside the package and one command hands them over:

```bash
asppy-guide                          # prints developers.md: conventions, object model, gotchas
asppy-guide --list                   # bundled brief + every page on asppy.org
asppy-guide --open prompt-builder    # opens a prompt builder in your browser
```

- **Agentic tools** (Claude Code, OpenCode, Codex, Cursor, Copilot): run `asppy-guide` and give the agent its output before asking for any ASP. Everything is on disk after `pip install`.
- **Chat assistants** (Gemini or ChatGPT in a browser) cannot read your disk. Copy the brief with `asppy-guide | clip` and paste it, or use a prompt builder to generate a complete prompt.

Skip this step and the model will invent an API that does not exist. Giving agents [developers.md](https://github.com/PieterCooreman/ASPPY/blob/main/developers.md) up front cuts development time and cost by 30 to 40% and clearly improves code quality, even with free models. It is the single highest-leverage thing you can do.

**Prompt builders** generate a complete, ready-to-send prompt:

- [MVC Prompt Builder](https://asppy.org/docs/prompt-builder/) for classic MVC-style ASPPY apps
- [SPA Prompt Builder](https://asppy.org/docs/prompt-builder-spa/) for single-page apps with a React front end and an ASPPY back end

---

## Built with ASPPY

ASPPY is not a proof of concept. It runs **production websites** for SaaS, healthcare, data portals, e-learning and AI publishing, used by real people every day.

<table>
  <tr>
    <td width="50%" valign="top">
      <a href="https://lifeadmin.be">
        <img src="https://raw.githubusercontent.com/PieterCooreman/ASPPY/main/docs/screenshots/lifeadmin.png" alt="LifeAdmin - team &amp; personal organization SaaS built on ASPPY" />
      </a>
      <p align="center"><strong><a href="https://lifeadmin.be">lifeadmin.be</a></strong></p>
      <p align="center">A multilingual SaaS platform for organizing life and work: shared workspaces, task management, project tracking, and real-time collaboration - all served by ASPPY.</p>
    </td>
    <td width="50%" valign="top">
      <a href="https://flowdent.be">
        <img src="https://raw.githubusercontent.com/PieterCooreman/ASPPY/main/docs/screenshots/flowdent.png" alt="FlowDent - dental practice management built on ASPPY" />
      </a>
      <p align="center"><strong><a href="https://flowdent.be">flowdent.be</a></strong></p>
      <p align="center">A complete, GDPR-compliant management suite for dental practices: waiting lists, inventory, digital signatures, tasks, and more - trilingual, 8+ modules, running on ASPPY.</p>
    </td>
  </tr>
  <tr>
    <td width="50%" valign="top">
      <a href="https://nomenclatuur.flowdent.be">
        <img src="https://raw.githubusercontent.com/PieterCooreman/ASPPY/main/docs/screenshots/nomenclatuur-flowdent.png" alt="FlowDent Nomenclature - RIZIV nomenclature browser built on ASPPY" />
      </a>
      <p align="center"><strong><a href="https://nomenclatuur.flowdent.be">nomenclatuur.flowdent.be</a></strong></p>
      <p align="center">A searchable database of 31,000+ Belgian RIZIV/INAMI nomenclature codes with filters, tariffs, and cumulation rules - data-heavy pages served fast by ASPPY.</p>
    </td>
    <td width="50%" valign="top">
      <a href="https://learnasppy.quickersite.com">
        <img src="https://raw.githubusercontent.com/PieterCooreman/ASPPY/main/docs/screenshots/learnasppy.png" alt="Learn ASPPY - e-learning platform built on ASPPY" />
      </a>
      <p align="center"><strong><a href="https://learnasppy.quickersite.com">learnasppy.quickersite.com</a></strong></p>
      <p align="center">A full e-learning platform (courses, lessons, enrollments, user accounts) built with Classic ASP and SQLite on ASPPY - and it teaches you ASPPY itself.</p>
    </td>
  </tr>
  <tr>
    <td width="50%" valign="top">
      <a href="https://autonome.quickersite.com">
        <img src="https://raw.githubusercontent.com/PieterCooreman/ASPPY/main/docs/screenshots/autonome.jpg" alt="Autonome - agentic CMS for fully autonomous AI-generated content built on ASPPY" />
      </a>
      <p align="center"><strong><a href="https://autonome.quickersite.com">autonome.quickersite.com</a></strong></p>
      <p align="center">An agentic CMS where multiple AI models autonomously generate, review, and publish text, image, video, and interactive content around ongoing themes - a live "mirror" of an interest field, built on ASPPY.</p>
    </td>
    <td width="50%" valign="top">
      <a href="https://snitz2026.quickersite.com">
        <img src="https://raw.githubusercontent.com/PieterCooreman/ASPPY/main/docs/screenshots/snitz.jpg" alt="SnitzModern - a 2026 re-imagining of Snitz Forums 2000 built on ASPPY" />
      </a>
      <p align="center"><strong><a href="https://snitz2026.quickersite.com">snitz2026.quickersite.com</a></strong></p>
      <p align="center">SnitzModern - a 2026 re-imagining of the classic Snitz Forums 2000 bulletin board, rebuilt from the ground up as a modern forum platform on ASPPY.</p>
    </td>
  </tr>
</table>

> Running your own site on ASPPY? Open an issue or a pull request with a link and a screenshot, and we will feature it here.

---

## What is supported

| Area | Coverage |
|------|----------|
| VBScript built-ins (strings, dates, math, arrays) | Near-complete |
| **JScript / JScript pages** (`<%@ LANGUAGE="JScript" %>`, `<script runat="server">`) | **Complete engine: ES3 + ES5/MS extensions, JSON, `Enumerator`, `VBArray`, mixed pages** |
| `Request` / `Response` / `Session` / `Application` / `Server` | Near-complete |
| `Scripting.Dictionary` / `Scripting.FileSystemObject` | Supported |
| `ADODB.Connection` / `Recordset` / `Command` / `Stream` | Partial |
| Database backends | SQLite, Access, Excel (read-only), ODBC, PostgreSQL |
| `VBScript.RegExp` | Supported |
| MSXML HTTP & DOM | Partial (security-sandboxed) |
| `CDO.Message` (SMTP) | Partial |
| POP3 / IMAP | Partial |
| `Global.asa` events | Supported |

ASPPY also ships helpers beyond Classic ASP: JSON encode and decode, ZIP, PDF generation, image processing and bcrypt password hashing, all available from VBScript through the global `ASPPY` object.

**Platforms:** Windows · Linux · macOS

---

## JScript pages

Classic ASP is not only VBScript. `<%@ LANGUAGE="JScript" %>` pages run here too, on
the same docroot, with the same ASP objects, and can even share a page with
VBScript blocks - each language calls the other's functions.

> **Experimental.** The JScript engine is newer than the VBScript one and has
> seen far fewer real sites. It is covered by its own suite (engine cases, golden
> pages, and the VBScript demo site as a regression guard), but expect gaps -
> reports with a small repro page are welcome.

```asp
<%@ LANGUAGE="JScript" %>
<%
var words = "the quick brown fox".split(" ");
Response.Write(words.map(function (w) { return w.toUpperCase(); }).join(" "));
%>
```

The engine implements ECMAScript 3 plus the ES5 and Microsoft pieces IIS exposes
(`JSON`, `Enumerator`, `VBArray`, `ActiveXObject`, `ScriptEngine`), honours
`<%@ LCID %>` / `<%@ CODEPAGE %>`, inherits the includer's language through
`#include`, supports `<script runat="server" language="JScript" src="...">`, and
reports failures as IIS-style `Microsoft JScript runtime error` pages with the
**line of the .asp file** and a caret on the offending token. COM objects keep
their IIS shape: `rs("f").Value`, `Request.QueryString("k").Count`/`.Item(i)` and
a missing request key as `undefined` all behave as they do on IIS.

Full details, supported built-ins, deviations and the test layout: **[JSCRIPT.md](JSCRIPT.md)**.

---

## Compatibility notes

ASPPY targets practical, app-level compatibility, not byte-for-byte IIS parity. Edge-case type coercion and COM-level quirks may differ. SQL is executed as-is by the underlying driver; no dialect translation is performed.

Migrating a critical application? Run your own regression tests against ASPPY alongside IIS before you cut over.

### Localization: 60 locales, verified against IIS

ASPPY implements the Classic ASP locale model - `Session.LCID`, `Response.LCID`, `<%@ LCID %>`, `GetLocale`/`SetLocale` - across **60 locales**. Formatting, parsing and collation are all locale-aware: `FormatNumber`/`FormatCurrency`/`FormatPercent`, `FormatDateTime`, `MonthName`/`WeekdayName`, `CDbl`/`CDate`/`IsNumeric`/`IsDate`, `Weekday`, and `StrComp` with `vbTextCompare`.

Two deliberate divergences, both chosen so that behaviour is deterministic across hosts:

- **Default locale is 1033 (en-US)** when nothing is set, rather than the host's system locale.
- **`CStr(date)` stays ISO** (`2024-03-05 14:07:09`) while no locale has been selected, so apps that concatenate dates into SQL keep working. Selecting a locale switches it to full IIS formatting.

See the [specifications page](https://asppy.org/docs/specifications/) for the supported locale list and details.

### Character encoding: UTF-8 by default - an intentional break from IIS

Classic ASP under IIS defaults to the **system ANSI codepage** of the host machine - typically `1252` on a Western Windows server, `932` on a Japanese one. ASPPY instead defaults to **UTF-8 (codepage 65001) everywhere**. This is a deliberate divergence, not an oversight:

- ASPPY runs on Linux and macOS, where "the system ANSI codepage" has no meaningful equivalent. There is no coherent host default to inherit.
- Every modern consumer - browsers, `fetch`, JSON APIs, HTML5 - assumes UTF-8.
- VBScript strings are Unicode internally. UTF-8 is the only encoding that round-trips them losslessly; every legacy codepage silently substitutes characters it cannot represent.

| Surface | ASPPY default | IIS default |
|---|---|---|
| `Session.CodePage` / `Response.CodePage` | `65001` | system ANSI (e.g. `1252`) |
| `Response.Charset` | `utf-8` | unset - header omits `charset` |
| `.asp` source files | UTF-8, BOM-tolerant, falls back to `cp1252` | BOM, else `@CODEPAGE`, else metabase |
| `Request.Form` / `Request.QueryString` | decoded as UTF-8 | decoded per `Session.CodePage` |
| `Server.URLEncode` | percent-encoded UTF-8 | percent-encoded per current codepage |

**What this means when migrating.** Pages served as `windows-1252` under IIS are served as UTF-8 by ASPPY and labelled as such in the `Content-Type` header, so browsers render them correctly with no source change. Legacy `.asp` files saved in `windows-1252` also need no conversion - ASPPY detects and decodes them automatically.

You only need to intervene where a **non-browser** consumer expects legacy bytes: CSV exports opened in Excel, fixed-format files for banking or EDI partners, or older integration endpoints that assume `iso-8859-1`. Set the encoding explicitly on those responses:

```asp
Response.Charset = "windows-1252"
```

---

## Ecosystem

| Resource | What it is |
|---|---|
| [Documentation](https://asppy.org/docs/) | Reference for every object, helper and command |
| [MVC Prompt Builder](https://asppy.org/docs/prompt-builder/) · [SPA Prompt Builder](https://asppy.org/docs/prompt-builder-spa/) | Ready-to-send prompts for AI coding tools |
| [Learn ASPPY](https://learnasppy.quickersite.com/) | Beginner-friendly course, built on ASPPY |
| [ASP Runner](https://pietercooreman.github.io/ASP-Runner/) | Run ASP/VBScript in the browser with WebAssembly, powered by ASPPY |

### Brand assets

The ASPPY logo, banner and pattern live in [`docs/brand/`](https://github.com/PieterCooreman/ASPPY/tree/main/docs/brand). Colours: Ink `#0B0F17`, Amber `#FFB224`, Ember `#FF6B2C`, Paper `#F7F5F0`. Type: Space Grotesk, Inter and JetBrains Mono.

---

## License

ASPPY is released under the MIT License. See [LICENSE](https://github.com/PieterCooreman/ASPPY/blob/main/LICENSE) for details.

---

## Legal Disclaimer

**Disclaimer of Affiliation**

ASPPY is an independent software project developed by Pieter Cooreman.

ASPPY is not affiliated, associated, authorized, endorsed by, or in any way officially connected with Microsoft Corporation, or any of its subsidiaries or its affiliates. The official Microsoft website can be found at https://www.microsoft.com.

The names "Microsoft," "Active Server Pages," "ASP," and "VBScript," as well as related names, marks, emblems, and images, are registered trademarks of Microsoft Corporation. The use of these trademarks within this project is purely for descriptive, identification, and reference purposes to indicate technical compatibility, and does not imply any association with, or endorsement by, the trademark holder.
