# Structure-level diff: workbook VBA vs repo worktree, non-ASCII masked.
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


def mask_non_ascii(line: str) -> str:
    return "".join(ch if ord(ch) < 128 else "~" for ch in line)


def norm_lines(text: str, mask: bool):
    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    lines = [ln.rstrip() for ln in lines]
    while lines and (lines[0].startswith("Attribute ") or lines[0] == ""):
        lines.pop(0)
    while lines and lines[-1] == "":
        lines.pop()
    if mask:
        lines = [mask_non_ascii(ln) for ln in lines]
    return lines


def main() -> int:
    vp = VBA_Parser(WORKBOOK)
    modules = {}
    for (_, _, vba_filename, vba_code) in vp.extract_macros():
        name = os.path.splitext(os.path.basename(vba_filename))[0]
        modules[name] = vba_code

    targets = ["modDeviceExpiryRefresh", "modEmissionReportCore"]
    out_lines = []
    for name in targets:
        repo_path = os.path.join(REPO, name + ".bas")
        with io.open(repo_path, "r", encoding="utf-8", errors="replace") as f:
            repo_raw = f.read()
        wb_raw = modules[name]
        # 1) masked structural diff (code-level differences only)
        wb_masked = norm_lines(wb_raw, mask=True)
        repo_masked = norm_lines(repo_raw, mask=True)
        diff = list(difflib.unified_diff(
            wb_masked, repo_masked,
            fromfile=f"workbook:{name}", tofile=f"repo-worktree:{name}.bas", lineterm=""))
        if not diff:
            out_lines.append(f"=== {name}: structurally IDENTICAL (non-ASCII masked) ===")
        else:
            out_lines.append(f"=== {name}: {sum(1 for d in diff if d.startswith('@@'))} structural hunk(s) ===")
            out_lines.extend(diff)
            out_lines.append("")
        # 2) line-count sanity
        out_lines.append(f"    lines: workbook={len(wb_masked)} repo={len(repo_masked)}")
        out_lines.append("")

    report = "\n".join(out_lines)
    with io.open(os.path.join(OUT_DIR, "structural-diff.txt"), "w", encoding="utf-8") as f:
        f.write(report)
    print(report[:9000])
    return 0


if __name__ == "__main__":
    sys.exit(main())
