"""只读提取附件 XLSM 全部 VBA 模块，与仓库同名模块规范化比对。"""

import difflib
import hashlib
import json
import re
from pathlib import Path

from oletools.olevba import VBA_Parser, VBA_Project

WORKBOOK = Path(__file__).resolve().parents[1] / "review-xlsm-sample.xlsm"
OUTPUT = Path(__file__).resolve().parent
REPO = OUTPUT.parents[1]


def normalized(source: str) -> list[str]:
    result = []
    for line in source.splitlines():
        line = line.strip()
        if not line or line.startswith("'") or line.startswith("Attribute "):
            continue
        parts = re.split(r'("(?:[^"]|"")*")', line)
        result.append("".join(
            part if index % 2 else re.sub(r"\s+", "", part).lower()
            for index, part in enumerate(parts)
        ))
    return result


def main() -> None:
    report = {
        "workbook_sha256": hashlib.sha256(WORKBOOK.read_bytes()).hexdigest(),
        "modules": {},
    }
    parser = VBA_Parser(str(WORKBOOK))
    try:
        for subfile in parser.ole_subfiles:
            subfile.find_vba_projects()
            for root, project_path, dir_path in subfile.vba_projects:
                project = VBA_Project(subfile.ole_file, root, project_path, dir_path)
                project.parse_project_stream()
                list(project.parse_modules())
                for module in project.modules:
                    name = module.name
                    source = module.code_raw.decode("utf-8", errors="replace").replace(
                        "\r\n", "\n"
                    )
                    (OUTPUT / f"wb-{name}.bas").write_text(source, encoding="utf-8")
                    entry = {"extracted": True, "repo_match": None}
                    repo_path = REPO / f"{name}.bas"
                    cls_path = REPO / f"{name}.cls"
                    target = repo_path if repo_path.exists() else (
                        cls_path if cls_path.exists() else None
                    )
                    if target is not None:
                        local = target.read_text(encoding="utf-8")
                        diff = list(difflib.unified_diff(
                            normalized(source), normalized(local), n=2
                        ))
                        entry["repo_file"] = target.name
                        entry["same_code"] = not diff
                        entry["diff_lines"] = len(diff)
                        if diff:
                            (OUTPUT / f"diff-{name}.txt").write_text(
                                "\n".join(diff) + "\n", encoding="utf-8"
                            )
                    report["modules"][name] = entry
    finally:
        parser.close()
    (OUTPUT / "comparison.json").write_text(
        json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )
    print(json.dumps(report, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
