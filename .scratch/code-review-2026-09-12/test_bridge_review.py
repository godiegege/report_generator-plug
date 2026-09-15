"""使用虚构账号和本机回环服务验证实际桥接进程，不访问计量系统。

本文件覆盖响应解码与失败分支；登录改成两层模型后同步更新，
两层认证本身的用例见 .scratch/login-model-two-layer/test_login_model.py。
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

import pytest


BRIDGE = Path(__file__).resolve().parents[2] / "calibration_bridge" / "bridge.vbs"

BOOTSTRAP_USER = "boot"
BOOTSTRAP_PASSWORD = "btest"
BUSINESS_USER = "review"
BUSINESS_CODE = "REV01"
BUSINESS_PASSWORD = "Rev1ew78"

PASSWORD_XOR_MASK = bytes([0x08, 0x05, 0x01, 0x0E, 0x07, 0x03, 0x08, 0x05])


def stored_password(password: str) -> str:
    """与桥接脚本一致的业务密码本地编码。"""
    return "".join(
        chr(value ^ mask)
        for value, mask in zip(password.encode("ascii"), PASSWORD_XOR_MASK)
    )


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


def packet(fields: tuple[bytes, ...], rows: list[tuple[str, ...]]) -> bytes:
    """构造字符串数据包，独立生成长度和元数据。"""
    metadata = b""
    for name in fields:
        metadata += bytes([len(name)]) + name + struct.pack("<HHHH", 1, 73, 0, 0)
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


@pytest.mark.parametrize(
    "scenario, expected_status, expected_message",
    [
        ("success", "QUERY_SUCCESS", ""),
        ("identity", "QUERY_SUCCESS", ""),
        ("compact_date", "QUERY_SUCCESS", ""),
        ("renew", "QUERY_SUCCESS", ""),
        ("missing", "DEVICE_NOT_FOUND", ""),
        ("multiple", "DEVICE_MULTIPLE_MATCHES", ""),
        ("empty_date", "NO_VALID_DATE", ""),
        ("invalid_date", "QUERY_FAILED", "EXPIRY_DATE_INVALID"),
        ("mismatch", "QUERY_FAILED", "DEVICE_NUMBER_MISMATCH"),
        ("corrupt", "QUERY_FAILED", "ZLIB_INVALID_OR_TOO_LARGE"),
        ("server_error", "QUERY_FAILED", "QUERY_HTTP_REJECTED"),
        ("auth_error", "QUERY_FAILED", "AUTH_REJECTED"),
    ],
)
def test_bridge_round_trip(
    scenario: str, expected_status: str, expected_message: str
) -> None:
    device = "设备甲&1"
    counts = {"login": 0, "user": 0, "query": 0}
    checks: list[bool] = []

    class Handler(BaseHTTPRequestHandler):
        def log_message(self, format: str, *args: object) -> None:
            return

        def do_POST(self) -> None:
            body = self.rfile.read(int(self.headers.get("Content-Length", "0")))
            if self.path == "/api/dssAuthentication/shake":
                counts["login"] += 1
                expected = base64.b64encode(
                    f"{BOOTSTRAP_USER}:{BOOTSTRAP_PASSWORD}".encode("utf-8")
                ).decode("ascii")
                checks.append(json.loads(body)["authentication"] == expected)
                self.send_response(200)
                self.send_header("Set-Cookie", "diocp_sid=review-session; Path=/")
                self.end_headers()
                self.wfile.write(json.dumps({
                    "_result": 1 if scenario == "auth_error" else 0,
                    "apicode": "review-token",
                }).encode())
                return
            checks.append(self.path == "/api/db_query")
            checks.append(self.headers.get("Cookie") == "diocp_sid=review-session")
            checks.append(self.headers.get("apicode") == "review-token")
            if b"from rsb" in body:
                self.send_user_record()
                return
            counts["query"] += 1
            checks.append(b"where upper(bzyqb.ccbh) like upper(:deviceNo) escape '!'" in body)
            checks.append(device.encode("utf-8") in body)
            if scenario == "renew" and counts["query"] == 1:
                self.send_response(401)
                self.end_headers()
                return
            if scenario == "server_error":
                self.send_response(500)
                self.end_headers()
                self.wfile.write(b"private-server-content")
                return
            expiry = "2027-05-29"
            if scenario == "compact_date":
                expiry = "20270529"
            if scenario == "empty_date":
                expiry = ""
            if scenario == "invalid_date":
                expiry = "2027-02-30"
            rows = [("OTHER" if scenario == "mismatch" else device, expiry)]
            if scenario == "missing":
                rows = []
            if scenario == "multiple":
                rows *= 2
            response = pack({
                "__result": 0, "main": packet((b"ccbh", b"yxrq"), rows)})
            self.send_response(200)
            if scenario != "identity":
                response = zlib.compress(response)
                self.send_header("Content-Encoding", "zlib")
            if scenario == "corrupt":
                response = response[:-2] + b"xx"
            self.end_headers()
            self.wfile.write(response)

        def send_user_record(self) -> None:
            counts["user"] += 1
            response = pack({"__result": 0, "main": packet(
                (b"ry_code", b"pwd"),
                [(BUSINESS_CODE, stored_password(BUSINESS_PASSWORD))],
            )})
            self.send_response(200)
            self.send_header("Content-Encoding", "zlib")
            self.end_headers()
            self.wfile.write(zlib.compress(response))

    server = ThreadingHTTPServer(("127.0.0.1", 0), Handler)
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
            "host": "127.0.0.1", "port": str(server.server_port),
            "budget_ms": "10000", "operation": "query",
        }.items():
            ET.SubElement(request, key).text = value
        process = subprocess.run(
            ["cscript.exe", "//NoLogo", str(BRIDGE)],
            input=ET.tostring(request), capture_output=True, timeout=20,
            creationflags=subprocess.CREATE_NO_WINDOW,
        )
        assert process.returncode == 0, process.stderr
        result = ET.fromstring(process.stdout)
        assert result.findtext("status") == expected_status, process.stdout
        assert result.findtext("message", "") == expected_message, process.stdout
        if expected_status == "QUERY_SUCCESS":
            assert result.findtext("date") == "2027-05-29"
        assert all(checks)
        assert counts["login"] == (2 if scenario == "renew" else 1)
        assert counts["user"] == (0 if scenario == "auth_error" else (
            2 if scenario == "renew" else 1
        ))
        assert counts["query"] == (0 if scenario == "auth_error" else (
            2 if scenario == "renew" else 1
        ))
        assert b"private-server-content" not in process.stdout + process.stderr
        assert b"review-token" not in process.stdout + process.stderr
    finally:
        server.shutdown()
        server.server_close()
        worker.join(timeout=2)
