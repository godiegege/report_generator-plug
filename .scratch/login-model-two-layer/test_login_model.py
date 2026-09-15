"""用虚构账号和本机回环服务验证两层登录模型，不访问真实计量系统。

覆盖：Bootstrap 握手只带接入凭据、业务用户查询与本地密码校验、
会话复用与被拒绝后重认证一次、以及各类失败错误码。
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

BOOTSTRAP_USER = "boot001"
BOOTSTRAP_PASSWORD = "boot-secret"
BUSINESS_USER = "login001"
BUSINESS_CODE = "RY001"
BUSINESS_PASSWORD = "Pw8Test1"
DEVICE = "设备甲&1"

PASSWORD_XOR_MASK = bytes([0x08, 0x05, 0x01, 0x0E, 0x07, 0x03, 0x08, 0x05])


def encode_business_password(password: str) -> str:
    """与桥接脚本一致的本地编码：stored[i] = password[i] XOR mask[i]。"""
    raw = password.encode("ascii")
    assert len(raw) == len(PASSWORD_XOR_MASK)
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
    """构造任意列数的字符串数据包，长度和元数据独立生成。"""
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


def user_rows(scenario: str) -> list[tuple[str, str]]:
    stored = encode_business_password(BUSINESS_PASSWORD)
    if scenario == "user_missing":
        return []
    if scenario == "user_code_missing":
        return [("", stored)]
    if scenario == "user_ambiguous":
        return [(BUSINESS_CODE, stored), ("RY002", stored)]
    if scenario == "wrong_password":
        return [(BUSINESS_CODE, encode_business_password("Zz9Wrong"))]
    return [(BUSINESS_CODE, stored)]


class Recorder:
    """记录每个请求的路径与正文，供断言使用。"""

    def __init__(self) -> None:
        self.calls: list[tuple[str, bytes]] = []
        self.checks: list[bool] = []

    def count(self, path: str) -> int:
        return sum(1 for item in self.calls if item[0] == path)

    def bodies(self, path: str) -> list[bytes]:
        return [body for item_path, body in self.calls if item_path == path]


def make_handler(scenario: str, recorder: Recorder) -> type[BaseHTTPRequestHandler]:
    class Handler(BaseHTTPRequestHandler):
        def log_message(self, format: str, *args: object) -> None:
            return

        def do_POST(self) -> None:
            body = self.rfile.read(int(self.headers.get("Content-Length", "0")))
            recorder.calls.append((self.path, body))
            if self.path == "/api/dssAuthentication/shake":
                self.handle_shake(body)
                return
            recorder.checks.append(self.path == "/api/db_query")
            recorder.checks.append(self.headers.get("Cookie") == "diocp_sid=stub-session")
            recorder.checks.append(self.headers.get("apicode") == "stub-token")
            if b"from rsb" in body:
                self.handle_user_query()
            else:
                self.handle_device_query(body)

        def handle_shake(self, body: bytes) -> None:
            expected = base64.b64encode(
                f"{BOOTSTRAP_USER}:{BOOTSTRAP_PASSWORD}".encode("utf-8")
            ).decode("ascii")
            recorder.checks.append(json.loads(body)["authentication"] == expected)
            key = "__result" if scenario == "double_underscore_result" else "_result"
            self.send_response(200)
            self.send_header("Set-Cookie", "diocp_sid=stub-session; Path=/")
            self.end_headers()
            self.wfile.write(
                json.dumps(
                    {key: 1 if scenario == "bootstrap_rejected" else 0,
                     "apicode": "stub-token"}
                ).encode()
            )

        def handle_user_query(self) -> None:
            served = sum(
                1 for path, body in recorder.calls
                if path == "/api/db_query" and b"from rsb" in body
            )
            if scenario == "user_query_rejected":
                self.send_response(500)
                self.end_headers()
                return
            if scenario == "user_session_rejected" or (
                scenario == "user_session_rejected_once" and served == 1
            ):
                self.send_response(401)
                self.end_headers()
                return
            response = pack(
                {"__result": 0, "main": packet(["ry_code", "pwd"], user_rows(scenario))}
            )
            self.send_response(200)
            self.send_header("Content-Encoding", "zlib")
            self.end_headers()
            self.wfile.write(zlib.compress(response))

        def handle_device_query(self, body: bytes) -> None:
            recorder.checks.append(
                b"where upper(bzyqb.ccbh) like upper(:deviceNo) escape '!'" in body
            )
            recorder.checks.append(b"bzyqb.yqbh = " not in body)
            recorder.checks.append(DEVICE.encode("utf-8") in body)
            recorder.checks.append(BUSINESS_CODE.encode("utf-8") in body)
            if scenario == "renew" and recorder.count("/api/db_query") == 2:
                self.send_response(401)
                self.end_headers()
                return
            response = pack(
                {"__result": 0, "main": packet(
                    ["yqbh", "ccbh", "yqmc", "yxrq"],
                    [("BZ00000001", DEVICE, "仪器", "2027-05-29")],
                )}
            )
            self.send_response(200)
            self.send_header("Content-Encoding", "zlib")
            self.end_headers()
            self.wfile.write(zlib.compress(response))

    return Handler


def run_bridge(
    scenario: str,
    recorder: Recorder,
    bootstrap_user: str = BOOTSTRAP_USER,
    bootstrap_password: str = BOOTSTRAP_PASSWORD,
    business_password: str = BUSINESS_PASSWORD,
) -> subprocess.CompletedProcess[bytes]:
    server = ThreadingHTTPServer(("127.0.0.1", 0), make_handler(scenario, recorder))
    worker = threading.Thread(target=server.serve_forever, daemon=True)
    worker.start()
    try:
        request = ET.Element("request")
        encoded = {
            "device": DEVICE,
            "bootstrap_user": bootstrap_user,
            "bootstrap_password": bootstrap_password,
            "user": BUSINESS_USER,
            "password": business_password,
        }
        for key, value in encoded.items():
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
        return subprocess.run(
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


def result_of(process: subprocess.CompletedProcess[bytes]) -> ET.Element:
    assert process.returncode == 0, process.stderr
    return ET.fromstring(process.stdout)


@pytest.mark.parametrize(
    "scenario, expected_status, expected_message, shakes, queries",
    [
        ("success", "QUERY_SUCCESS", "", 1, 2),
        ("double_underscore_result", "QUERY_SUCCESS", "", 1, 2),
        ("renew", "QUERY_SUCCESS", "", 2, 4),
        ("bootstrap_rejected", "QUERY_FAILED", "AUTH_REJECTED", 1, 0),
        ("user_query_rejected", "QUERY_FAILED", "BUSINESS_USER_QUERY_REJECTED", 1, 1),
        # 业务用户查询被会话层拒绝：清空会话重做两层认证，整轮只重试一次
        ("user_session_rejected_once", "QUERY_SUCCESS", "", 2, 3),
        ("user_session_rejected", "QUERY_FAILED", "AUTH_SESSION_EXPIRED", 2, 2),
        ("user_code_missing", "QUERY_FAILED", "BUSINESS_USER_RECORD_INVALID", 1, 1),
        ("user_missing", "QUERY_FAILED", "BUSINESS_USER_NOT_FOUND", 1, 1),
        ("user_ambiguous", "QUERY_FAILED", "BUSINESS_USER_AMBIGUOUS", 1, 1),
        ("wrong_password", "QUERY_FAILED", "BUSINESS_AUTH_REJECTED", 1, 1),
    ],
)
def test_two_layer_login(
    scenario: str,
    expected_status: str,
    expected_message: str,
    shakes: int,
    queries: int,
) -> None:
    recorder = Recorder()
    process = run_bridge(scenario, recorder)
    result = result_of(process)

    assert result.findtext("status") == expected_status, process.stdout
    assert result.findtext("message", "") == expected_message, process.stdout
    if expected_status == "QUERY_SUCCESS":
        assert result.findtext("date") == "2027-05-29"
    assert all(recorder.checks)
    assert recorder.count("/api/dssAuthentication/shake") == shakes
    assert recorder.count("/api/db_query") == queries

    combined = process.stdout + process.stderr
    assert b"stub-token" not in combined
    assert b"stub-session" not in combined
    for _, body in recorder.calls:
        assert BUSINESS_PASSWORD.encode("utf-8") not in body
        assert BUSINESS_PASSWORD.encode("utf-16-le") not in body


def test_business_user_query_is_fixed_and_parameterised() -> None:
    recorder = Recorder()
    process = run_bridge("success", recorder)
    result_of(process)

    user_body = recorder.bodies("/api/db_query")[0]
    assert b"from rsb" in user_body
    assert b"left join rjsydwb" in user_body
    assert b"isnull(canload, '') <> '1'" in user_body
    for param in (b"yfdm", b"Name", b"ayfdm"):
        assert param in user_body
    assert user_body.count(BUSINESS_USER.encode("utf-8")) == 3
    # 业务用户查询不带审计元数据；设备查询带业务用户代码
    assert b"__usermodule" not in user_body
    device_body = recorder.bodies("/api/db_query")[1]
    assert b"__usermodule" in device_body
    assert BUSINESS_CODE.encode("utf-8") in device_body


def test_bootstrap_password_only_reaches_shake() -> None:
    recorder = Recorder()
    process = run_bridge("success", recorder)
    result_of(process)

    for path, body in recorder.calls:
        if path == "/api/db_query":
            assert BOOTSTRAP_PASSWORD.encode("utf-8") not in body
            assert BOOTSTRAP_USER.encode("utf-8") not in body


@pytest.mark.parametrize("password", ["Pw8Test", "Pw8Test12", "密码密码密码密码"])
def test_unconfirmed_password_length_is_refused(password: str) -> None:
    recorder = Recorder()
    process = run_bridge("success", recorder, business_password=password)
    result = result_of(process)

    assert result.findtext("status") == "QUERY_FAILED"
    assert result.findtext("message") == "AUTH_ALGORITHM_UNCONFIRMED"
    # 813779f 起未确认的密码形式在握手之前就拒绝，不发出任何请求
    assert recorder.calls == []


def test_missing_bootstrap_credential_makes_no_request() -> None:
    recorder = Recorder()
    process = run_bridge("success", recorder, bootstrap_password="")
    result = result_of(process)

    assert result.findtext("status") == "QUERY_FAILED"
    assert result.findtext("message") == "BOOTSTRAP_CREDENTIAL_UNAVAILABLE"
    assert recorder.calls == []
