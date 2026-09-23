"""只替换 VBA 工程，保持原工作簿的所有其他包部件完全一致。"""

import argparse
import hashlib
import json
from pathlib import Path
from zipfile import ZipFile

from oletools.olevba import VBA_Parser, VBA_Project

from extract_workbook import normalized


def module_sources(path: Path) -> dict[str, list[str]]:
    sources = {}
    parser = VBA_Parser(str(path))
    try:
        for subfile in parser.ole_subfiles:
            subfile.find_vba_projects()
            for root, project_path, dir_path in subfile.vba_projects:
                project = VBA_Project(subfile.ole_file, root, project_path, dir_path)
                project.parse_project_stream()
                list(project.parse_modules())
                for module in project.modules:
                    try:
                        source = module.code_raw.decode("utf-8")
                    except UnicodeDecodeError:
                        source = module.code_str
                    sources[module.name] = normalized(source)
    finally:
        parser.close()
    return sources


def main() -> None:
    cli = argparse.ArgumentParser()
    cli.add_argument("source", type=Path)
    cli.add_argument("intermediate", type=Path)
    cli.add_argument("output", type=Path)
    args = cli.parse_args()
    evidence = Path(__file__).resolve().parent
    repo = evidence.parent.parent
    if args.output.exists():
        raise FileExistsError(args.output)
    original_hash = hashlib.sha256(args.source.read_bytes()).hexdigest()
    with ZipFile(args.source) as source, ZipFile(args.intermediate) as intermediate:
        if any("signature" in name.lower() for name in source.namelist()):
            raise ValueError("原文件包含签名部件，需要单独处理签名。")
        with ZipFile(args.output, "x") as result:
            result.comment = source.comment
            for entry in source.infolist():
                content = source.read(entry.filename)
                if entry.filename == "xl/vbaProject.bin":
                    content = intermediate.read(entry.filename)
                result.writestr(entry, content)
    with ZipFile(args.source) as source, ZipFile(args.output) as result:
        assert source.namelist() == result.namelist()
        assert result.testzip() is None
        changed_parts = [
            name for name in source.namelist() if source.read(name) != result.read(name)
        ]
        assert changed_parts == ["xl/vbaProject.bin"], changed_parts
    original_modules = module_sources(args.source)
    fixed_modules = module_sources(args.output)
    assert original_modules.keys() == fixed_modules.keys()
    changed_modules = sorted(
        name for name in original_modules if original_modules[name] != fixed_modules[name]
    )
    expected = ["modDeviceExpiryRefresh", "modEmissionReportCore"]
    assert changed_modules == expected, changed_modules
    for name in expected:
        local = (repo / (name + ".bas")).read_text(encoding="utf-8")
        assert fixed_modules[name] == normalized(local), name
    assert hashlib.sha256(args.source.read_bytes()).hexdigest() == original_hash
    report = {
        "output": str(args.output),
        "original_sha256": original_hash,
        "output_sha256": hashlib.sha256(args.output.read_bytes()).hexdigest(),
        "changed_parts": changed_parts,
        "changed_modules": changed_modules,
        "matches_repository": True,
        "other_parts_identical": True,
        "module_count": len(fixed_modules),
    }
    (evidence / "delivery-verification.json").write_text(
        json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )
    print(json.dumps(report, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
