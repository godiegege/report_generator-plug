"""把 calibration_bridge/bridge.vbs 生成为可导入的 VBA 模块 modCalibrationBridgeScript.bas。

桥接脚本以 Base64（纯 ASCII）嵌入，因此不受 VBA 导入时系统代码页的影响，
脚本字节在释放后与仓库中的源文件完全一致。

用法（在仓库根目录执行）：

    python tools/build_bridge_script_module.py

    python tools/build_bridge_script_module.py --check   # 只校验，不写文件

修改 bridge.vbs 后必须重新运行本脚本，否则内嵌副本会停留在旧版本。
"""

from __future__ import annotations

import argparse
import base64
import hashlib
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
SCRIPT_PATH = REPO_ROOT / "calibration_bridge" / "bridge.vbs"
MODULE_PATH = REPO_ROOT / "modCalibrationBridgeScript.bas"

MODULE_NAME = "modCalibrationBridgeScript"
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
    add("' 内嵌计量查询桥接脚本（自动生成，请勿手工编辑）")
    add("'")
    add("' 由 tools/build_bridge_script_module.py 从 calibration_bridge/bridge.vbs 生成。")
    add("' 脚本以 Base64 嵌入，导入 VBA 时不受系统代码页影响；")
    add("' modCalibrationBridge 在需要时把它释放到本机缓存目录再交给 cscript 执行。")
    add("'")
    add("' 改动 bridge.vbs 后必须重新运行生成脚本，并复跑")
    add("' modCalibrationBridgeSelfTest.RunEmbeddedBridgeScriptSelfTests。")
    add("'" + "=" * 72)
    add("")
    add(f"' 源脚本字节数，释放后用于校验写盘完整性")
    add(f"Public Const BRIDGE_SCRIPT_BYTES As Long = {len(raw)}")
    add("")
    add("' 源脚本 SHA-1，用作本机缓存目录名：脚本一变就落到新目录，不会复用旧副本")
    add(f'Public Const BRIDGE_SCRIPT_SHA1 As String = "{digest}"')
    add("")
    add("' 完整脚本的 Base64 文本")
    add("Public Function BridgeScriptBase64() As String")
    add("    Dim parts As String")
    for index in range(len(chunks)):
        add(f"    parts = parts & Chunk{index + 1:02d}()")
    add("    BridgeScriptBase64 = parts")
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
                        help="只校验已生成的模块是否与当前 bridge.vbs 一致")
    args = parser.parse_args()

    if not SCRIPT_PATH.is_file():
        print(f"找不到桥接脚本：{SCRIPT_PATH}", file=sys.stderr)
        return 2

    raw = SCRIPT_PATH.read_bytes()
    generated = build_module(raw)

    # 与其它 .bas 一致：UTF-8 无 BOM。中文只出现在注释里，
    # Base64 正文本身是纯 ASCII，因此导入时不受系统代码页影响。
    payload = generated.encode("utf-8")

    if args.check:
        if not MODULE_PATH.is_file():
            print(f"内嵌模块尚未生成：{MODULE_PATH}", file=sys.stderr)
            return 1
        if MODULE_PATH.read_bytes() != payload:
            print("内嵌模块与当前 bridge.vbs 不一致，请重新运行生成脚本。", file=sys.stderr)
            return 1
        print(f"一致：{len(raw)} 字节，SHA-1 {hashlib.sha1(raw).hexdigest()}")
        return 0

    MODULE_PATH.write_bytes(payload)
    print(f"已生成 {MODULE_PATH.name}："
          f"{len(raw)} 字节，SHA-1 {hashlib.sha1(raw).hexdigest()}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
