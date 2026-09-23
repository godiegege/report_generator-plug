# Extract VBA module streams as raw bytes and decode as UTF-8 directly.
import io
import os
import re
import sys
import zipfile

import olefile
from oletools.olevba import decompress_stream

WORKBOOK = (
    r"D:\Program Files (x86)\deepseekHarness\data\attachments\v1\files\2b"
    r"\2b44191d5cff610fb6fb6e1b99bef1e798949d84f1d5250624cb1eb80ce2b04a"
    r"\19753-2024混动报告-19753-2024-WLTC-20260901-新模块.xlsm"
)
OUT_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "extracted-utf8")
os.makedirs(OUT_DIR, exist_ok=True)

# .xlsm is a zip; the VBA project lives in xl/vbaProject.bin (OLE2 inside).
import tempfile
with zipfile.ZipFile(WORKBOOK) as zf:
    vba_bin = zf.read("xl/vbaProject.bin")
tmp_bin = os.path.join(tempfile.gettempdir(), "review-vbaProject.bin")
with open(tmp_bin, "wb") as f:
    f.write(vba_bin)
ole = olefile.OleFileIO(tmp_bin)
count = 0
for entry in ole.listdir(streams=True, storages=False):
    path = "/".join(entry)
    base = entry[-1]
    if not path.startswith("VBA/") or not re.match(r"(mod|cls|Sheet|ThisWorkbook)", base):
        continue
    raw = ole.openstream(entry).read()
    # Module stream: PerformanceCache followed by compressed container (starts 0x01).
    # Scan candidate offsets until one decompresses cleanly.
    decompressed = None
    for idx in range(len(raw)):
        if raw[idx] != 0x01:
            continue
        try:
            candidate = decompress_stream(bytearray(raw[idx:]))
        except Exception:
            continue
        if candidate:
            decompressed = candidate
            break
    if decompressed is None:
        print(f"{path}: decompress failed at all offsets")
        continue
    text = decompressed.decode("utf-8", errors="replace")
    name = path.split("/")[-1]
    with io.open(os.path.join(OUT_DIR, name + ".bas"), "w", encoding="utf-8") as f:
        f.write(text)
    ok = "生产" in text or "设备" in text or text.isascii()
    print(f"{name}: {len(text.splitlines())} lines, utf8-ok={ok}")
    count += 1
print(f"total {count}")
