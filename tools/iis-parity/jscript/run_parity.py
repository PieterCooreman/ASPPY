"""Compare ASPPY's JScript engine with results recorded on IIS 10.

    python tools/iis-parity/jscript/run_parity.py            # all groups
    python tools/iis-parity/jscript/run_parity.py num asp    # some groups

Run it from a checkout that contains the JScript engine. It renders pages
offline through asppycli.py and prints every check that differs from IIS.
Set TZ=Europe/Brussels (Linux/macOS) for the date checks; on Windows the
system time zone has to be the Brussels/Paris one.
"""
import os
import re
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.abspath(os.path.join(HERE, "..", "..", ".."))
PAGE = os.path.join(HERE, "pages", "jsp_run.asp")
QUERY = "g=%s&id=1&id=2&one=5&empty=&acc=caf%%C3%%A9"
GROUPS = ("lang", "text", "num", "err", "asp")


def read_lines(*parts):
    with open(os.path.join(HERE, *parts), encoding="utf-8") as f:
        return f.read().splitlines()


def numbered(lines):
    found = (re.match(r"(\d+) (.*)", line) for line in lines)
    return {int(m[1]): m[2] for m in found if m}


def render(group, start):
    query = QUERY % group
    if start > 1:
        query += "&from=%d" % start
    done = subprocess.run(
        [sys.executable, os.path.join(ROOT, "asppycli.py"), PAGE, "--query", query],
        capture_output=True, encoding="utf-8", errors="replace")
    return done.stdout.split("\n")


def run_group(group):
    tests = read_lines("pages", "jsp_%s.txt" % group)
    results, start = {}, 1
    while start <= len(tests):
        new = {n: r for n, r in numbered(render(group, start)).items() if n >= start}
        results.update(new)
        last = max(new, default=start - 1)
        if last >= len(tests):
            break
        # The page stopped early. The check that stopped it has no result, an
        # empty one, or the closing "DONE" line right behind its number.
        if last < start or (new[last] and not new[last].startswith("DONE")):
            last += 1
        results[last] = "(page stopped)"
        start = last + 1
    return tests, results


def main():
    total = different = 0
    for group in sys.argv[1:] or GROUPS:
        expected = numbered(read_lines("iis", "%s.txt" % group))
        tests, results = run_group(group)
        bad = 0
        for n, test in enumerate(tests, 1):
            got = results.get(n, "(no result)")
            if got != expected[n]:
                bad += 1
                print("%s %d | %s\n    IIS:   %s\n    ASPPY: %s"
                      % (group, n, test, expected[n], got))
        print("== %s: %d of %d differ\n" % (group, bad, len(tests)))
        total += len(tests)
        different += bad
    print("Total: %d of %d differ from IIS" % (different, total))


if __name__ == "__main__":
    main()
