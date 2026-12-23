# JScript parity checks against IIS

799 small JScript checks and 5 mixed pages, with the results recorded on
IIS 10 (JScript engine 11.0, Dutch Windows, time zone Brussels, 22 December 2026).

```bash
TZ=Europe/Brussels python tools/iis-parity/jscript/run_parity.py
```

| Path | Content |
|---|---|
| `pages/jsp_run.asp?g=<group>` | Runs every line of `jsp_<group>.txt` through `eval` and prints its value |
| `pages/jsp_lang.txt`, `text`, `num`, `err`, `asp` | The checks, one per line |
| `pages/jsp_mx1.asp` ... `jsp_mx5.asp` | Mixed VBScript/JScript pages. Compare these by hand; request them with `?id=1&id=2&one=5` |
| `iis/` | The output of IIS |

## Reading the results

The first letter is the type: `n` number, `s` string, `b` boolean, `E` error
(the low 16 bits of `e.number`, or the thrown value). `{e9}` is a character code.

Not every difference is a bug:

- `JSON`, `Object.keys`, `Array.prototype.map` and similar do not exist in this
  JScript. Having them is a harmless extra.
- `toLocaleString`, decimal commas and `Waar` (True) come from the Dutch locale.
- `if (...) 1; else 2` checks the completion value of `eval`, which pages
  rarely use.
- The recordset is in memory. No database driver was compared.
- Checks such as `Session("a")=1` run inside `eval`. An engine that accepts this
  assignment on a page but not in `eval` fails all of them for one reason.
