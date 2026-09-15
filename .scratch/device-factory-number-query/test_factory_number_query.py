"""桥接脚本按出厂编号 ccbh 精确匹配的回环验证，不访问真实计量系统。

覆盖：查询条件只用 bzyqb.ccbh = :deviceNo、不再按管理编号 yqbh 匹配、
前导零与首尾空格处理、0/1/多条匹配的判定、返回记录 ccbh 不一致时拒绝，
以及成功结果附带的管理编号、仪器名称、检定日期和 sid。
"""

import base64
import json
import struct
import subprocess
import threading
import xml.etree.ElementTree as ET
import zlib
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

BRIDGE = Path(__file__).resolve().parents[2] / "calibration_bridge" / "bridge.vbs"

BOOTSTRAP_USER = "boot001"
BOOTSTRAP_PASSWORD = "boot-secret"
BUSINESS_USER = "login001"
BUSINESS_CODE = "RY001"
BUSINESS_PASSWORD = "Pw8Test1"
PASSWORD_XOR_MASK = bytes([0x08, 0x05, 0x01, 0x0E, 0x07, 0x03, 0x08, 0x05])

FIELDS = ["yqbh", "ccbh", "yqmc", "jdrq", "yxrq", "sid"]
# 与现场截图一致：管理编号 BZ26090009，出厂编号 0045502987，电子天平
BALANCE = ("BZ26090009", "0045502987", "电子天平", "20250827", "20260826", "1207")


def encode_business_password(password: str) -> str:
    raw = password.encode("ascii")
    return "".join(chr(value ^ mask) for value, mask in zip(raw, PASSWORD_XOR_MASK))


def pack(value: object) -> bytes:
    """构造测试所需的少量标准消息包类型。"""
    if isinstance(value, str):
        raw = value.encode("utf-8")
        return b"\xda" + struct.pack(">H", len(raw)) + raw
    if isinstance(value, bytes):
        return b"\xc6" + struct.pack(">I", len(value)) + value
    if isinstance(value, int):
        return bytes([value])
    if isinstance(value, dict):
        return bytes([0x80 + len(value)]) + b"".join(
            pack(key) + pack(item) for key, item in value.items()
        )
    raise TypeError(type(value))


def packet(fields: list[str], rows: list[tuple[str, ...]]) -> bytes:
    """构造任意列数的字符串数据包。"""
    metadata = b""
    for name in fields:
        raw = name.encode("ascii")
        metadata += bytes([len(raw)]) + raw + struct.pack("<HHHH", 1, 73, 0, 0)
    metadata += b"\0\0"
    status_bytes = (len(fields) + 3) // 4
    header = struct.pack(
        "<IiiHiiH", 3185580438, 1, 0, len(fields), len(rows), 0, 24 + len(metadata)
    )
    body = b""
    for row in rows:
        body += b"\0" + b"\0" * status_bytes
        for value in row:
            raw = value.encode("utf-8")
            body += bytes([len(raw)]) + raw
    return header + metadata + body


def make_handler(device_rows: list[tuple[str, ...]], bodies: list[bytes]):
    class Handler(BaseHTTPRequestHandler):
        def log_message(self, format: str, *args: object) -> None:
            return

        def do_POST(self) -> None:
            body = self.rfile.read(int(self.headers.get("Content-Length", "0")))
            if self.path == "/api/dssAuthentication/shake":
                self.send_response(200)
                self.send_header("Set-Cookie", "diocp_sid=stub-session; Path=/")
                self.end_headers()
                self.wfile.write(json.dumps({"__result": 0, "apicode": "stub-token"}).encode())
                return
            if b"from rsb" in body:
                stored = encode_business_password(BUSINESS_PASSWORD)
                payload = packet(["ry_code", "pwd"], [(BUSINESS_CODE, stored)])
            else:
                bodies.append(body)
                payload = packet(FIELDS, device_rows)
            self.send_response(200)
            self.send_header("Content-Encoding", "zlib")
            self.end_headers()
            self.wfile.write(zlib.compress(pack({"__result": 0, "main": payload})))

    return Handler


def run_bridge(device: str, device_rows: list[tuple[str, ...]]) -> tuple[ET.Element, list[bytes]]:
    bodies: list[bytes] = []
    server = ThreadingHTTPServer(("127.0.0.1", 0), make_handler(device_rows, bodies))
    worker = threading.Thread(target=server.serve_forever, daemon=True)
    worker.start()
    try:
        request = ET.Element("request")
        for key, value in {
            "device": device,
            "bootstrap_user": BOOTSTRAP_USER,
            "bootstrap_password": BOOTSTRAP_PASSWORD,
            "user": BUSINESS_USER,
            "password": BUSINESS_PASSWORD,
        }.items():
            ET.SubElement(request, key).text = base64.b64encode(
                value.encode("utf-16-le")
            ).decode()
        for key, value in {
            "host": "127.0.0.1",
            "port": str(server.server_port),
            "budget_ms": "10000",
            "operation": "query",
        }.items():
            ET.SubElement(request, key).text = value
        process = subprocess.run(
            ["cscript.exe", "//NoLogo", str(BRIDGE)],
            input=ET.tostring(request),
            capture_output=True,
            timeout=20,
            creationflags=subprocess.CREATE_NO_WINDOW,
        )
    finally:
        server.shutdown()
        server.server_close()
        worker.join(timeout=2)
    assert process.returncode == 0, process.stderr
    return ET.fromstring(process.stdout), bodies


def utf16_text(encoded: str | None) -> str:
    return base64.b64decode(encoded or "").decode("utf-16-le")


def test_query_matches_factory_number_only_and_returns_record_details() -> None:
    result, bodies = run_bridge("0045502987", [BALANCE])

    assert len(bodies) == 1
    body = bodies[0]
    assert b"where bzyqb.ccbh = :deviceNo" in body
    assert b"bzyqb.yqbh = " not in body
    assert b":yqbh" not in body
    assert b"deviceNo" in body
    assert b"0045502987" in body

    assert result.findtext("status") == "QUERY_SUCCESS"
    assert result.findtext("date") == "2026-08-26"
    assert utf16_text(result.findtext("device")) == "0045502987"
    assert result.findtext("management_number") == "BZ26090009"
    assert utf16_text(result.findtext("device_name")) == "电子天平"
    assert result.findtext("calibration_date") == "2025-08-27"
    assert result.findtext("sid") == "1207"


def test_leading_zeros_survive_and_surrounding_spaces_are_trimmed() -> None:
    result, bodies = run_bridge("  0045502987 ", [BALANCE])

    body = bodies[0]
    # 出厂编号只以完整的 0045502987 出现，没有被数值化成 45502987
    assert body.count(b"45502987") == body.count(b"0045502987") == 1
    assert utf16_text(result.findtext("device")) == "0045502987"
    assert result.findtext("status") == "QUERY_SUCCESS"


def test_no_row_is_not_found() -> None:
    result, bodies = run_bridge("0045502987", [])

    assert len(bodies) == 1
    assert result.findtext("status") == "DEVICE_NOT_FOUND"
    assert result.findtext("management_number") == ""


def test_multiple_rows_are_ambiguous_and_not_chosen() -> None:
    second = ("BZ26090010",) + BALANCE[1:]
    result, _ = run_bridge("0045502987", [BALANCE, second])

    assert result.findtext("status") == "DEVICE_MULTIPLE_MATCHES"
    assert result.findtext("date") == ""


def test_returned_factory_number_must_equal_request() -> None:
    stripped = ("BZ26090009", "45502987") + BALANCE[2:]
    result, _ = run_bridge("0045502987", [stripped])

    assert result.findtext("status") == "QUERY_FAILED"
    assert result.findtext("message") == "DEVICE_NUMBER_MISMATCH"


def test_failure_result_keeps_detail_nodes_empty() -> None:
    result, _ = run_bridge("0045502987", [])

    for name in ("management_number", "device_name", "calibration_date", "sid"):
        assert result.findtext(name) == ""
