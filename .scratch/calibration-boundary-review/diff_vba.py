# Real unified diff between workbook VBA and repo sources.
import difflib
import os
import sys

from oletools.olevba import VBA_Parser

WORKBOOK = (
    r"D:\Program Files (x86)\deepseekHarness\data\attachments\v1\files\2b"
    r"\2b44191d5cff610fb6fb6e1b99bef1e798949d84f1d5250624cb1eb80ce2b04a"
    r"\19753-2024混动报告-19753-2024-WLTC-20260901-新模块.xlsm"
)
OUT_DIR = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(os.path.dirname(OUT_DIR))  # workspace root


def norm(text: str):
    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    lines = [ln.rstrip() for ln in lines]
    # Drop VBE export header and leading blank lines.
    while lines and (lines[0].startswith("Attribute ") or lines[0] == ""):
        lines.pop(0)
    while lines and lines[-1] == "":
        lines.pop()
    return lines


def main() -> int:
    vp = VBA_Parser(WORKBOOK)
    modules = {}
    for (_, _, vba_filename, vba_code) in vp.extract_macros():
        name = os.path.splitext(os.path.basename(vba_filename))[0]
        modules[name] = vba_code

    report = []
    for fn in sorted(os.listdir(REPO)):
        if not fn.lower().endswith((".bas", ".cls")):
            continue
        name = os.path.splitext(fn)[0]
        with open(os.path.join(REPO, fn), "r", encoding="utf-8", errors="replace") as f:
            repo_lines = norm(f.read())
        if name not in modules:
            report.append(f"=== {name}: NOT IN WORKBOOK ===")
            continue
        wb_lines = norm(modules[name])
        diff = list(difflib.unified_diff(
            wb_lines, repo_lines, fromfile=f"workbook:{name}", tofile=f"repo:{fn}", lineterm=""))
        if not diff:
            report.append(f"=== {name}: IDENTICAL ===")
        else:
            hunk_count = sum(1 for d in diff if d.startswith("@@"))
            report.append(f"=== {name}: {hunk_count} hunk(s), +{sum(1 for d in diff if d.startswith('+') and not d.startswith('+++'))} -{sum(1 for d in diff if d.startswith('-') and not d.startswith('---'))} ===")
            report.extend(diff[:200])
            if len(diff) > 200:
                report.append(f"... ({len(diff) - 200} more diff lines)")

    out = "\n".join(report)
    with open(os.path.join(OUT_DIR, "module-diff.txt"), "w", encoding="utf-8") as f:
        f.write(out)
    print(out[:6000])
    return 0


if __name__ == "__main__":
    sys.exit(main())
