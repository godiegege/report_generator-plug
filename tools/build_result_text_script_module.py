"""把 result_extract/result_text.ps1 生成为可导入的 VBA 模块 modArkResultTextScript.bas。

结果识别在本机读取 PDF/DOCX 文字时由 modArkFileText 释放并执行该脚本。脚本以 Base64
（纯 ASCII）嵌入，不受 VBA 导入时系统代码页影响，释放后与仓库源文件逐字节一致。
分块方式与 tools/build_bridge_script_module.py 相同。

用法（在仓库根目录执行）：

    python tools/build_result_text_script_module.py

    python tools/build_result_text_script_module.py --check   # 只校验，不写文件

修改 result_text.ps1 后必须重新运行本脚本，否则内嵌副本会停留在旧版本。
"""

from __future__ import annotations

import argparse
import base64
import hashlib
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
SCRIPT_PATH = REPO_ROOT / "result_extract" / "result_text.ps1"
MODULE_PATH = REPO_ROOT / "modArkResultTextScript.bas"

MODULE_NAME = "modArkResultTextScript"
# 每行 Base64 字面量长度：VBA 单行上限 1023 字符，留足缩进和引号余量。
CHARS_PER_LINE = 800
# 每个分块函数的行数：VBA 单个过程的编译代码上限 64KB，这里每块约 6.4KB。
LINES_PER_CHUNK = 8


def build_module(raw: bytes) -> str:
    encoded = base64.b64encode(raw).decode("ascii")
    digest = hashlib.sha1(raw).hexdigest()

    lines = [encoded[i:i + CHARS_PER_LINE] for i in range(0, len(encoded), CHARS_PER_LINE)]
    chunks = [lines[i:i + LINES_PER_CHUNK] for i in range(0, len(lines), LINES_PER_CHUNK)]

    out: list[str] = []
    add = out.append

    add(f'Attribute VB_Name = "{MODULE_NAME}"')
    add("Option Explicit")
    add("Option Private Module")
    add("")
    add("'" + "=" * 72)
    add("' 内嵌结果识别文字提取脚本（自动生成，请勿手工编辑）")
    add("'")
    add("' 由 tools/build_result_text_script_module.py 从 result_extract/result_text.ps1 生成。")
    add("' 脚本以 Base64 嵌入，导入 VBA 时不受系统代码页影响；")
    add("' modArkFileText 读取 PDF/DOCX 时把它释放到临时目录，交给 PowerShell 执行。")
    add("'" + "=" * 72)
    add("")
    add("' 源脚本字节数，释放后用于校验写盘完整性")
    add(f"Public Const RESULT_TEXT_SCRIPT_BYTES As Long = {len(raw)}")
    add("")
    add("' 源脚本 SHA-1")
    add(f'Public Const RESULT_TEXT_SCRIPT_SHA1 As String = "{digest}"')
    add("")
    add("' 完整脚本的 Base64 文本")
    add("Public Function ResultTextScriptBase64() As String")
    add("    Dim parts As String")
    for index in range(len(chunks)):
        add(f"    parts = parts & Chunk{index + 1:02d}()")
    add("    ResultTextScriptBase64 = parts")
    add("End Function")

    for index, chunk in enumerate(chunks):
        add("")
        add(f"Private Function Chunk{index + 1:02d}() As String")
        add("    Dim s As String")
        for line in chunk:
            add(f'    s = s & "{line}"')
        add(f"    Chunk{index + 1:02d} = s")
        add("End Function")

    add("")
    return "\r\n".join(out)


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--check", action="store_true",
                        help="只校验已生成的模块是否与当前 result_text.ps1 一致")
    args = parser.parse_args()

    if not SCRIPT_PATH.is_file():
        print(f"找不到文字提取脚本：{SCRIPT_PATH}", file=sys.stderr)
        return 2

    raw = SCRIPT_PATH.read_bytes()
    payload = build_module(raw).encode("utf-8")

    if args.check:
        if not MODULE_PATH.is_file():
            print(f"内嵌模块尚未生成：{MODULE_PATH}", file=sys.stderr)
            return 1
        if MODULE_PATH.read_bytes() != payload:
            print("内嵌模块与当前 result_text.ps1 不一致，请重新运行生成脚本。", file=sys.stderr)
            return 1
        print(f"一致：{len(raw)} 字节，SHA-1 {hashlib.sha1(raw).hexdigest()}")
        return 0

    MODULE_PATH.write_bytes(payload)
    print(f"已生成 {MODULE_PATH.name}："
          f"{len(raw)} 字节，SHA-1 {hashlib.sha1(raw).hexdigest()}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
