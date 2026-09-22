# Definitive diff: workbook VBA vs repo working tree, with encoding fix-up.
import difflib
import io
import os
import sys

from oletools.olevba import VBA_Parser

WORKBOOK = (
    r"D:\Program Files (x86)\deepseekHarness\data\attachments\v1\files\2b"
    r"\2b44191d5cff610fb6fb6e1b99bef1e798949d84f1d5250624cb1eb80ce2b04a"
    r"\19753-2024混动报告-19753-2024-WLTC-20260901-新模块.xlsm"
)
OUT_DIR = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(os.path.dirname(OUT_DIR))


def fix_encoding(text: str) -> str:
    """oletools may decode UTF-8 VBA streams as GBK/cp1252; repair if needed."""
    if "生产" in text or "设备" in text:
        return text
    for codec in ("gbk", "latin-1", "cp1252"):
        try:
            repaired = text.encode(codec, errors="strict").decode("utf-8", errors="strict")
            if "生产" in repaired or "设备" in repaired:
                return repaired
        except (UnicodeEncodeError, UnicodeDecodeError):
            continue
    return text


def norm_lines(text: str):
    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    lines = [ln.rstrip() for ln in lines]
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
        modules[name] = fix_encoding(vba_code)

    targets = ["modDeviceExpiryRefresh", "modEmissionReportCore"]
    out_lines = []
    for name in targets:
        repo_path = os.path.join(REPO, name + ".bas")
        with io.open(repo_path, "r", encoding="utf-8", errors="replace") as f:
            repo_lines = norm_lines(f.read())
        wb_lines = norm_lines(modules[name])
        diff = list(difflib.unified_diff(
            wb_lines, repo_lines,
            fromfile=f"workbook:{name}", tofile=f"repo-worktree:{name}.bas", lineterm=""))
        if not diff:
            out_lines.append(f"=== {name}: IDENTICAL to working tree ===")
        else:
            out_lines.append(f"=== {name}: {sum(1 for d in diff if d.startswith('@@'))} hunk(s) ===")
            out_lines.extend(diff)
            out_lines.append("")

    report = "\n".join(out_lines)
    with io.open(os.path.join(OUT_DIR, "changed-modules-diff.txt"), "w", encoding="utf-8") as f:
        f.write(report)
    print(report[:8000])
    return 0


if __name__ == "__main__":
    sys.exit(main())
