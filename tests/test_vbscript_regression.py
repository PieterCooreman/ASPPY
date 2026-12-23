"""Regression cover for the VBScript side of the engine.

The JScript work touched shared code - the page compiler, the node cache and
the runner - so the upstream VBScript demo site has to keep rendering exactly
as before. ``www_test`` is that site; ``asppy-check`` renders every page and
flags non-200 responses, warnings and empty output.

A few demo pages exercise the optional extras (MSXML/``lxml`` for XPath,
``fpdf2`` for PDF, ``pillow`` for images). A bare ``pip install -e .`` is a
supported install, so when the only failures are "this page needs an extra",
the suite reports a skip instead of a failure. Install ``.[all]`` to render
the whole site.
"""

import contextlib
import io
import os
import sys
import unittest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from ASPPY import check  # noqa: E402

# Words that only appear when a page failed because an optional dependency is
# absent. Keep this list close to the hints raised by ASPPY itself.
_MISSING_EXTRA = (
    "needs the lxml package",
    "needs the fpdf2 package",
    "needs the pillow package",
    "needs the bcrypt package",
    "pip install lxml",
    "pip install fpdf2",
    "pip install pillow",
    "pip install bcrypt",
)


class TestVbscriptDemoSite(unittest.TestCase):
    def test_all_demo_pages_render(self):
        out = io.StringIO()
        with contextlib.redirect_stdout(out):
            rc = check.main(["www_test"])
        report = out.getvalue()
        if rc == 0:
            return
        failed = [
            line.strip()
            for line in report.splitlines()
            if line.strip().startswith(("FAIL", "  "))
            and (line.strip().startswith("FAIL") or ":" in line)
        ]
        detail = "\n".join(line for line in report.splitlines() if line.strip())
        only_missing_extras = all(
            any(hint in line for hint in _MISSING_EXTRA) for line in failed
        )
        if failed and only_missing_extras:
            self.skipTest(
                "www_test pages needing optional extras were skipped; "
                "install with: pip install -e \".[all]\"\n" + detail
            )
        self.assertEqual(rc, 0, msg=detail)


if __name__ == "__main__":
    unittest.main()
