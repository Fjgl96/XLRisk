"""Static checks of the VBA sources in Source/, outside Excel.

    python tests/lint_vba.py

They catch, before a build, mistakes that Excel only reports when the module compiles:

- every file is Windows-1252 text with CRLF line endings (what the VBA editor imports);
- a line that starts with an operator or a comma continues the previous line, so the previous
  line must end with " _" (a missing continuation is a syntax error that leaves the whole module
  uncompiled);
- every name in RiskFunctionList (the inputs XLRisk detects) and in ResultFunctionList (what Swap
  Functions replaces) is a public function of the add-in.

Exit code 0 when every check passes, 1 otherwise.
"""
import pathlib
import re
import sys

ROOT = pathlib.Path(__file__).resolve().parents[1]
SOURCE = ROOT / "Source"
CONTINUES = re.compile(r"^(&|\+|-|\*|/|,|\)|And\b|Or\b|Then\b)", re.IGNORECASE)

problems = []
code = {}
for path in sorted(SOURCE.iterdir()):
    if path.suffix.lower() not in (".bas", ".cls", ".frm"):
        continue
    raw = path.read_bytes()
    try:
        text = raw.decode("cp1252")
    except UnicodeDecodeError as e:
        problems.append(f"{path.name}: not Windows-1252 text ({e})")
        continue
    if raw.count(b"\n") != raw.count(b"\r\n"):
        problems.append(f"{path.name}: line endings are not all CRLF")
    lines = text.replace("\r\n", "\n").split("\n")
    code[path.name] = lines
    previous = ""
    for number, line in enumerate(lines, 1):
        stripped = line.strip()
        if not stripped or stripped.startswith("'") or stripped.lower().startswith("attribute "):
            continue
        if CONTINUES.match(stripped) and not previous.rstrip().endswith(" _"):
            problems.append(f"{path.name}:{number}: continues the previous line, which does not end with ' _'")
        # the code part of the line, without a trailing comment outside quotes
        previous = re.sub(r"'[^\"]*$", "", line)

public = set()
for lines in code.values():
    for line in lines:
        m = re.match(r"\s*(Public\s+)?Function\s+(\w+)\s*\(", line, re.IGNORECASE)
        if m and not re.match(r"\s*Private", line, re.IGNORECASE):
            public.add(m.group(2).lower())


def listed(function_name):
    """Names in the Array(...) returned by a list function."""
    text = "\n".join("\n".join(lines) for lines in code.values())
    m = re.search(rf"Function {function_name}\(\) As Variant(.*?)End Function", text, re.S)
    return re.findall(r'"(Risk\w+)"', m.group(1)) if m else []


for list_name in ("RiskFunctionList", "ResultFunctionList"):
    names = listed(list_name)
    if not names:
        problems.append(f"{list_name} not found")
    for name in names:
        if name.lower() not in public:
            problems.append(f"{list_name} names {name}, which is not a public function")

if problems:
    print("\n".join(problems))
    sys.exit(1)
print(f"OK: {len(code)} files, {sum(len(v) for v in code.values())} lines, "
      f"{len(listed('RiskFunctionList'))} risk functions, {len(listed('ResultFunctionList'))} result functions")
