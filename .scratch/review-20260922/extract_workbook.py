"""只读提取本轮审查模块，保留原始 UTF-8 源码并比较代码。"""

import difflib
import hashlib
import json
import re
from pathlib import Path

from oletools.olevba import VBA_Parser, VBA_Project


def normalized(source: str) -> list[str]:
    result = []
    for line in source.splitlines():
        line = line.strip()
        if not line or line.startswith("'") or line.startswith("Attribute "):
            continue
        # VBE 会调整标识符大小写和空格；字符串内容保留原样。
        parts = re.split(r'("(?:[^"]|"")*")', line)
        result.append("".join(
            part if index % 2 else re.sub(r"\s+", "", part).lower()
            for index, part in enumerate(parts)
        ))
    return result


def main() -> None:
    workbook = Path(
        r"C:\Users\lyb\Desktop\19753-2024混动报告-19753-2024-WLTC-20260901-新模块.xlsm"
    )
    output = Path(__file__).resolve().parent
    repo = output.parent.parent
    targets = {"modDeviceExpiryRefresh", "modEmissionReportCore"}
    report = {"workbook_sha256": hashlib.sha256(workbook.read_bytes()).hexdigest()}
    parser = VBA_Parser(str(workbook))
    try:
        for subfile in parser.ole_subfiles:
            subfile.find_vba_projects()
            for root, project_path, dir_path in subfile.vba_projects:
                project = VBA_Project(subfile.ole_file, root, project_path, dir_path)
                project.parse_project_stream()
                list(project.parse_modules())
                for module in project.modules:
                    if module.name not in targets:
                        continue
                    source = module.code_raw.decode("utf-8").replace("\r\n", "\n")
                    path = output / (module.name + ".workbook.bas")
                    path.write_text(source, encoding="utf-8")
                    local = (repo / (module.name + ".bas")).read_text(encoding="utf-8")
                    before, after = normalized(source), normalized(local)
                    diff = list(difflib.unified_diff(before, after, n=3))
                    (output / (module.name + ".diff.txt")).write_text(
                        "\n".join(diff) + "\n", encoding="utf-8"
                    )
                    report[module.name] = {"same_code": not diff, "diff_lines": len(diff)}
    finally:
        parser.close()
    (output / "workbook-comparison.json").write_text(
        json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )
    print(json.dumps(report, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
