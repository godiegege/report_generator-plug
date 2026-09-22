# Final diff via git diff --no-index (fast), workbook extraction vs repo worktree.
import io
import os
import subprocess
import sys

OUT_DIR = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(os.path.dirname(OUT_DIR))
EX_DIR = os.path.join(OUT_DIR, "extracted-utf8")
REPORT = os.path.join(OUT_DIR, "final-diff.txt")


def norm_file(src: str, dst: str):
    with io.open(src, "r", encoding="utf-8", errors="replace") as f:
        lines = f.read().replace("\r\n", "\n").replace("\r", "\n").split("\n")
    lines = [ln.rstrip() for ln in lines]
    while lines and (lines[0].startswith("Attribute ") or lines[0] == ""):
        lines.pop(0)
    while lines and lines[-1] == "":
        lines.pop()
    # Drop empty lines entirely: blank-line artifacts (VBE vs stream) carry no
    # semantics for review; code-level differences still show.
    lines = [ln for ln in lines if ln != ""]
    with io.open(dst, "w", encoding="utf-8", newline="\n") as f:
        f.write("\n".join(lines) + "\n")


def main() -> int:
    tmp_dir = os.path.join(OUT_DIR, "norm")
    os.makedirs(tmp_dir, exist_ok=True)
    targets = sys.argv[1:] or sorted(
        n[:-4] for n in os.listdir(EX_DIR) if n.endswith(".bas") and n.startswith("mod"))
    out_lines = []
    for name in targets:
        ext = ".cls" if name.startswith("cls") else ".bas"
        wb_path = os.path.join(EX_DIR, name + ".bas")
        repo_path = os.path.join(REPO, name + ext)
        if not os.path.exists(wb_path):
            out_lines.append(f"=== {name}: NOT EXTRACTED ===")
            continue
        if not os.path.exists(repo_path):
            out_lines.append(f"=== {name}: no repo file ===")
            continue
        wb_norm = os.path.join(tmp_dir, name + ".wb.bas")
        repo_norm = os.path.join(tmp_dir, name + ".repo.bas")
        norm_file(wb_path, wb_norm)
        norm_file(repo_path, repo_norm)
        proc = subprocess.run(
            ["git", "diff", "--no-index", "--stat", "-U3", wb_norm, repo_norm],
            capture_output=True, text=True, encoding="utf-8", errors="replace")
        stat = (proc.stdout or "").strip()
        if not stat:
            out_lines.append(f"=== {name}: IDENTICAL to working tree ===")
        else:
            out_lines.append(f"=== {name} ===")
            out_lines.append(stat)
            proc2 = subprocess.run(
                ["git", "diff", "--no-index", "-U3", wb_norm, repo_norm],
                capture_output=True, text=True, encoding="utf-8", errors="replace")
            body = (proc2.stdout or "").splitlines()
            out_lines.extend(body[4:200])  # skip headers, cap output
            if len(body) > 200:
                out_lines.append(f"... ({len(body) - 200} more diff lines)")
        out_lines.append("")

    report = "\n".join(out_lines)
    with io.open(REPORT, "w", encoding="utf-8") as f:
        f.write(report)
    print(report[:9000])
    return 0


if __name__ == "__main__":
    sys.exit(main())
