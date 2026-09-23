# Extract VBA modules from the workbook and compare with repo sources.
import hashlib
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


def norm(text: str) -> str:
    # Normalize line endings and strip trailing whitespace for comparison.
    lines = [line.rstrip() for line in text.replace("\r\n", "\n").split("\n")]
    return "\n".join(lines).strip()


def main() -> int:
    vp = VBA_Parser(WORKBOOK)
    modules = {}
    for (_, _, vba_filename, vba_code) in vp.extract_macros():
        name = os.path.splitext(os.path.basename(vba_filename))[0]
        modules[name] = vba_code
    print(f"workbook modules: {len(modules)}")
    for name in sorted(modules):
        print(f"  {name}: {len(modules[name].splitlines())} lines")

    # Compare against repo .bas/.cls files.
    print("\n--- comparison with repo sources ---")
    repo_files = {}
    for fn in os.listdir(REPO):
        if fn.lower().endswith((".bas", ".cls")):
            with open(os.path.join(REPO, fn), "r", encoding="utf-8", errors="replace") as f:
                repo_files[os.path.splitext(fn)[0]] = f.read()

    for name in sorted(repo_files):
        repo_src = repo_files[name]
        # Strip VBE export header attributes from repo source for comparison.
        lines = repo_src.replace("\r\n", "\n").split("\n")
        body = [ln for ln in lines if not ln.startswith("Attribute ")]
        repo_body = norm("\n".join(body))
        if name in modules:
            wb_body = norm(modules[name])
            if wb_body == repo_body:
                print(f"  {name}: IDENTICAL")
            else:
                wb_lines = wb_body.split("\n")
                rp_lines = repo_body.split("\n")
                diff_count = sum(1 for a, b in zip(wb_lines, rp_lines) if a != b)
                diff_count += abs(len(wb_lines) - len(rp_lines))
                print(f"  {name}: DIFFERS (~{diff_count} lines, wb={len(wb_lines)} repo={len(rp_lines)})")
        else:
            print(f"  {name}: NOT IN WORKBOOK")

    print("\n--- workbook-only modules ---")
    for name in sorted(modules):
        if name not in repo_files:
            print(f"  {name}")

    # Save extracted modules for detailed review.
    ex_dir = os.path.join(OUT_DIR, "extracted")
    os.makedirs(ex_dir, exist_ok=True)
    for name, code in modules.items():
        safe = "".join(ch if ch.isalnum() or ch in "._-" else "_" for ch in name)
        with open(os.path.join(ex_dir, safe + ".bas"), "w", encoding="utf-8") as f:
            f.write(code)
    print(f"\nextracted to {ex_dir}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
