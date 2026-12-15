#!/usr/bin/env python3
"""tummail.py - Cross-platform CLI and MCP server for TUM / MWN Exchange (EWS).

Zero third-party dependencies (Python 3.9+ standard library only).
Supports Windows, macOS, and Linux/WSL via native NTLMv2 + RFC 5929 Channel
Binding (Extended Protection for Authentication) and OS-native credential stores
(Windows Credential Manager, macOS Keychain, Linux Secret Service / secret-tool).
"""

from __future__ import annotations

import argparse
import base64
import ctypes
import ctypes.wintypes
from datetime import datetime, timedelta, timezone
import fnmatch
import getpass
import hashlib
import hmac
import html
import http.client
import json
import mimetypes
import os
from pathlib import Path
import platform
import re
import shutil
import socket
import ssl
import struct
import subprocess
import sys
import tempfile
import time
from typing import Optional
import urllib.parse
import xml.etree.ElementTree as ET
from xml.sax.saxutils import escape as xml_escape

VERSION = "1.1.0"
DEFAULT_EWS_URL = "https://mail.tum.de/EWS/Exchange.asmx"
DEFAULT_DOMAIN = "ADS"
MAX_REF_CACHE = 5000
MAX_ATTACHMENT_BYTES = 25 * 1024 * 1024

NST = "http://schemas.microsoft.com/exchange/services/2006/types"
NSM = "http://schemas.microsoft.com/exchange/services/2006/messages"
NS_SOAP = "http://schemas.xmlsoap.org/soap/envelope/"
NS = {"t": NST, "m": NSM, "s": NS_SOAP}

DEFER_TAG_XML = '<t:ExtendedFieldURI PropertyTag="16367" PropertyType="SystemTime"/>'
MEETING_PROPS = [
    "calendar:Start",
    "calendar:End",
    "calendar:Location",
    "calendar:Organizer",
    "calendar:MyResponseType",
    "calendar:IsAllDayEvent",
    "meeting:AssociatedCalendarItemId",
]
LIST_PROPS = [
    "item:Subject",
    "message:From",
    "item:DateTimeReceived",
    "message:IsRead",
    "item:HasAttachments",
    "item:Preview",
    "item:DisplayTo",
    "item:Categories",
    "item:Flag",
    "item:Importance",
    "item:ItemClass",
    "item:IsDraft",
]
GET_PROPS = [
    "item:Subject",
    "item:Body",
    "message:From",
    "message:Sender",
    "message:ToRecipients",
    "message:CcRecipients",
    "message:BccRecipients",
    "message:ReplyTo",
    "item:DateTimeReceived",
    "item:DateTimeSent",
    "message:IsRead",
    "item:HasAttachments",
    "item:Attachments",
    "item:Categories",
    "item:Flag",
    "item:Importance",
    "message:InternetMessageId",
    "item:InReplyTo",
    "item:ConversationId",
    "item:IsDraft",
    "item:ItemClass",
    "item:Size",
]

FOLDER_ALIASES = {
    "inbox": "inbox",
    "drafts": "drafts",
    "draft": "drafts",
    "sent": "sentitems",
    "sentitems": "sentitems",
    "sent items": "sentitems",
    "deleted": "deleteditems",
    "deleteditems": "deleteditems",
    "deleted items": "deleteditems",
    "trash": "deleteditems",
    "junk": "junkemail",
    "junkemail": "junkemail",
    "junk email": "junkemail",
    "spam": "junkemail",
    "outbox": "outbox",
    "root": "msgfolderroot",
    "msgfolderroot": "msgfolderroot",
}

READ_OPS = {
    "GetItem",
    "FindItem",
    "FindFolder",
    "GetFolder",
    "ResolveNames",
    "GetConversationItems",
    "GetAttachment",
    "GetUserConfiguration",
}
TRANSIENT_ERRORS = {
    "ErrorServerBusy",
    "ErrorTimeoutExpired",
    "ErrorInternalServerTransientError",
    "ErrorMailboxStoreUnavailable",
    "ErrorConnectionFailed",
    "ErrorMailboxMoveInProgress",
}
FRIENDLY_ERRORS = {
    "ErrorItemNotFound": "Item not found: it was already sent, moved, or deleted, or the ref is stale. List/get again for a fresh ref.",
    "ErrorAccessDenied": "Access denied by the server for this item or folder.",
    "ErrorQuotaExceeded": "Mailbox quota exceeded. Free space (empty Deleted Items or remove large attachments) before writing.",
    "ErrorMessageSizeExceeded": "Message too large for the server. Share big files via a cloud link (e.g., LRZ Sync+Share) instead.",
    "ErrorInvalidRecipients": "At least one recipient address is invalid.",
}

# Representative IANA -> Windows TimeZone IDs for Exchange TimeZoneContext
IANA_TO_WINDOWS_TZ = {
    "UTC": "UTC",
    "Etc/UTC": "UTC",
    "Etc/GMT": "UTC",
    "Europe/Berlin": "W. Europe Standard Time",
    "Europe/Zurich": "W. Europe Standard Time",
    "Europe/Vienna": "W. Europe Standard Time",
    "Europe/Amsterdam": "W. Europe Standard Time",
    "Europe/Rome": "W. Europe Standard Time",
    "Europe/Stockholm": "W. Europe Standard Time",
    "Europe/Oslo": "W. Europe Standard Time",
    "Europe/Copenhagen": "Romance Standard Time",
    "Europe/Paris": "Romance Standard Time",
    "Europe/Brussels": "Romance Standard Time",
    "Europe/Madrid": "Romance Standard Time",
    "Europe/Warsaw": "Central European Standard Time",
    "Europe/Prague": "Central Europe Standard Time",
    "Europe/Budapest": "Central Europe Standard Time",
    "Europe/London": "GMT Standard Time",
    "Europe/Dublin": "GMT Standard Time",
    "Europe/Lisbon": "GMT Standard Time",
    "Europe/Athens": "GTB Standard Time",
    "Europe/Bucharest": "GTB Standard Time",
    "Europe/Helsinki": "FLE Standard Time",
    "Europe/Kiev": "FLE Standard Time",
    "Europe/Kyiv": "FLE Standard Time",
    "Europe/Istanbul": "Turkey Standard Time",
    "Europe/Moscow": "Russian Standard Time",
    "America/New_York": "Eastern Standard Time",
    "America/Toronto": "Eastern Standard Time",
    "America/Chicago": "Central Standard Time",
    "America/Denver": "Mountain Standard Time",
    "America/Los_Angeles": "Pacific Standard Time",
    "America/Vancouver": "Pacific Standard Time",
    "America/Sao_Paulo": "E. South America Standard Time",
    "Asia/Shanghai": "China Standard Time",
    "Asia/Beijing": "China Standard Time",
    "Asia/Hong_Kong": "China Standard Time",
    "Asia/Taipei": "Taipei Standard Time",
    "Asia/Tokyo": "Tokyo Standard Time",
    "Asia/Seoul": "Korea Standard Time",
    "Asia/Singapore": "Singapore Standard Time",
    "Asia/Kolkata": "India Standard Time",
    "Asia/Dubai": "Arabian Standard Time",
    "Australia/Sydney": "AUS Eastern Standard Time",
    "Australia/Melbourne": "AUS Eastern Standard Time",
    "Pacific/Auckland": "New Zealand Standard Time",
}

MIME_MAP = {
    ".pdf": "application/pdf",
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".gif": "image/gif",
    ".txt": "text/plain",
    ".md": "text/markdown",
    ".csv": "text/csv",
    ".json": "application/json",
    ".zip": "application/zip",
    ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    ".pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    ".ics": "text/calendar",
    ".eml": "message/rfc822",
}


class TumMailError(Exception):
    """Structured application error with machine-readable error code."""

    def __init__(self, code: str, message: str) -> None:
        super().__init__(message)
        self.code = code
        self.message = message

    def __str__(self) -> str:
        return f"{self.code}: {self.message}" if self.code else self.message


def _force_utf8_stdio() -> None:
    for stream_name in ("stdin", "stdout", "stderr"):
        stream = getattr(sys, stream_name, None)
        if stream is not None and hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass


# --------------------------------------------------------------------- Paths & Config

def get_app_dir() -> Path:
    override = os.environ.get("TUM_MAIL_HOME", "").strip()
    if override:
        return Path(override).expanduser()
    sys_name = platform.system()
    if sys_name == "Windows":
        base = os.environ.get("LOCALAPPDATA") or str(Path.home() / "AppData" / "Local")
        return Path(base) / "tum-mail"
    if sys_name == "Darwin":
        return Path.home() / "Library" / "Application Support" / "tum-mail"
    xdg = os.environ.get("XDG_CONFIG_HOME") or str(Path.home() / ".config")
    return Path(xdg) / "tum-mail"


def get_cache_dir() -> Path:
    override = os.environ.get("TUM_MAIL_HOME", "").strip()
    if override:
        return Path(override).expanduser() / "cache"
    sys_name = platform.system()
    if sys_name in ("Windows", "Darwin"):
        return get_app_dir() / "cache"
    xdg = os.environ.get("XDG_CACHE_HOME") or str(Path.home() / ".cache")
    return Path(xdg) / "tum-mail"


def _atomic_write_text(path: Path, text: str, mode: int = 0o600) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(prefix=f".{path.name}.", dir=str(path.parent))
    try:
        try:
            os.chmod(tmp_name, mode)
        except Exception:
            pass
        with os.fdopen(fd, "w", encoding="utf-8", newline="\n") as f:
            f.write(text)
        os.replace(tmp_name, path)
        try:
            os.chmod(path, mode)
        except Exception:
            pass
    except Exception:
        try:
            os.unlink(tmp_name)
        except Exception:
            pass
        raise


def load_config() -> dict:
    cfg_path = get_app_dir() / "config.json"
    if not cfg_path.exists():
        return {}
    try:
        data = json.loads(cfg_path.read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def save_config(cfg: dict) -> None:
    cfg_path = get_app_dir() / "config.json"
    _atomic_write_text(cfg_path, json.dumps(cfg, indent=2, ensure_ascii=False) + "\n", mode=0o600)


def get_default_download_dir(cfg: dict) -> Path:
    custom = (cfg.get("download_dir") or "").strip()
    if custom:
        return Path(custom).expanduser()
    return Path.home() / "Downloads" / "tum-mail"


def detect_iana_timezone() -> Optional[str]:
    tz_env = os.environ.get("TZ", "").strip()
    if tz_env:
        tz_clean = tz_env.lstrip(":")
        if "/" in tz_clean or tz_clean in IANA_TO_WINDOWS_TZ:
            return tz_clean
    lt = Path("/etc/localtime")
    if lt.is_symlink():
        try:
            target = str(lt.resolve())
            if "zoneinfo/" in target:
                return target.split("zoneinfo/", 1)[1]
        except Exception:
            pass
    tz_file = Path("/etc/timezone")
    if tz_file.exists():
        try:
            val = tz_file.read_text(encoding="utf-8").strip()
            if val:
                return val
        except Exception:
            pass
    return None


def map_iana_to_windows_tz(iana: Optional[str]) -> Optional[str]:
    if not iana:
        return None
    if iana in IANA_TO_WINDOWS_TZ:
        return IANA_TO_WINDOWS_TZ[iana]
    if iana in set(IANA_TO_WINDOWS_TZ.values()):
        return iana
    return None


def get_windows_tz_id(cfg: Optional[dict] = None) -> str:
    if cfg and cfg.get("timezone"):
        mapped = map_iana_to_windows_tz(str(cfg["timezone"]).strip())
        return mapped or str(cfg["timezone"]).strip()
    if platform.system() == "Windows":
        try:
            import winreg  # type: ignore

            with winreg.OpenKey(
                winreg.HKEY_LOCAL_MACHINE,
                r"SYSTEM\CurrentControlSet\Control\TimeZoneInformation",
            ) as key:
                val, _ = winreg.QueryValueEx(key, "TimeZoneKeyName")
                if val:
                    return str(val)
        except Exception:
            pass
    iana = detect_iana_timezone()
    mapped = map_iana_to_windows_tz(iana)
    if mapped:
        return mapped
    # Check local offset for common Central European local time fallback
    now_local = datetime.now().astimezone()
    off = now_local.utcoffset()
    if off in (timedelta(hours=1), timedelta(hours=2)):
        return "W. Europe Standard Time"
    if off == timedelta(0):
        return "UTC"
    return "W. Europe Standard Time"


# --------------------------------------------------------------------- Pure-Python MD4 & NTLMv2

def _left_rotate32(x: int, n: int) -> int:
    x &= 0xFFFFFFFF
    return ((x << n) | (x >> (32 - n))) & 0xFFFFFFFF


def md4_digest(data: bytes) -> bytes:
    """RFC 1320 MD4 digest implemented in pure Python (OpenSSL 3 safe)."""
    bit_len = (len(data) * 8) & 0xFFFFFFFFFFFFFFFF
    padded = bytearray(data)
    padded.append(0x80)
    while (len(padded) % 64) != 56:
        padded.append(0)
    padded.extend(struct.pack("<Q", bit_len))

    a0, b0, c0, d0 = 0x67452301, 0xEFCDAB89, 0x98BADCFE, 0x10325476

    r1_s = (3, 7, 11, 19)
    r2_k = (0, 4, 8, 12, 1, 5, 9, 13, 2, 6, 10, 14, 3, 7, 11, 15)
    r2_s = (3, 5, 9, 13)
    r3_k = (0, 8, 4, 12, 2, 10, 6, 14, 1, 9, 5, 13, 3, 11, 7, 15)
    r3_s = (3, 9, 11, 15)

    for offset in range(0, len(padded), 64):
        x = struct.unpack_from("<16I", padded, offset)
        a, b, c, d = a0, b0, c0, d0

        # Round 1
        for i in range(16):
            f = (b & c) | ((~b) & d)
            a = _left_rotate32(a + f + x[i], r1_s[i & 3])
            a, b, c, d = d, a, b, c

        # Round 2
        for i in range(16):
            g = (b & c) | (b & d) | (c & d)
            a = _left_rotate32(a + g + x[r2_k[i]] + 0x5A827999, r2_s[i & 3])
            a, b, c, d = d, a, b, c

        # Round 3
        for i in range(16):
            h = b ^ c ^ d
            a = _left_rotate32(a + h + x[r3_k[i]] + 0x6ED9EBA1, r3_s[i & 3])
            a, b, c, d = d, a, b, c

        a0 = (a0 + a) & 0xFFFFFFFF
        b0 = (b0 + b) & 0xFFFFFFFF
        c0 = (c0 + c) & 0xFFFFFFFF
        d0 = (d0 + d) & 0xFFFFFFFF

    return struct.pack("<4I", a0, b0, c0, d0)


def _read_der_tlv(buf: bytes, pos: int) -> tuple[int, bytes, int]:
    tag = buf[pos]
    pos += 1
    length = buf[pos]
    pos += 1
    if length & 0x80:
        num_bytes = length & 0x7F
        length = int.from_bytes(buf[pos : pos + num_bytes], "big")
        pos += num_bytes
    return tag, buf[pos : pos + length], pos + length


def compute_tls_server_end_point_cbt(der_cert: bytes) -> bytes:
    """Compute RFC 5929 tls-server-end-point GSS channel-binding MD5 hash."""
    hash_alg = hashlib.sha256
    try:
        _, cert_body, _ = _read_der_tlv(der_cert, 0)
        _, _tbs, p = _read_der_tlv(cert_body, 0)
        _, sig_alg_seq, _ = _read_der_tlv(cert_body, p)
        tag, oid_bytes, _ = _read_der_tlv(sig_alg_seq, 0)
        if tag == 0x06:
            # sha384WithRSAEncryption / ecdsa-with-SHA384
            if oid_bytes in (
                bytes.fromhex("2a864886f70d01010c"),
                bytes.fromhex("2a8648ce3d040303"),
            ):
                hash_alg = hashlib.sha384
            # sha512WithRSAEncryption / ecdsa-with-SHA512
            elif oid_bytes in (
                bytes.fromhex("2a864886f70d01010d"),
                bytes.fromhex("2a8648ce3d040304"),
            ):
                hash_alg = hashlib.sha512
    except Exception:
        hash_alg = hashlib.sha256

    cert_digest = hash_alg(der_cert).digest()
    appdata = b"tls-server-end-point:" + cert_digest
    # GSS_CHANNEL_BINDINGS_STRUCT: InitiatorAddrType(0), InitiatorLen(0),
    # AcceptorAddrType(0), AcceptorLen(0), ApplicationDataLen(len)
    gss_cb = struct.pack("<IIIII", 0, 0, 0, 0, len(appdata)) + appdata
    return hashlib.md5(gss_cb).digest()


NTLMSSP_NEGOTIATE_UNICODE = 0x00000001
NTLMSSP_REQUEST_TARGET = 0x00000004
NTLMSSP_NEGOTIATE_NTLM = 0x00000200
NTLMSSP_NEGOTIATE_ALWAYS_SIGN = 0x00008000
NTLMSSP_NEGOTIATE_EXTENDED_SESSIONSECURITY = 0x00080000
NTLMSSP_NEGOTIATE_TARGET_INFO = 0x00800000
NTLMSSP_NEGOTIATE_VERSION = 0x02000000
NTLMSSP_NEGOTIATE_128 = 0x20000000
NTLMSSP_NEGOTIATE_56 = 0x80000000

NTLM_CLIENT_FLAGS = (
    NTLMSSP_NEGOTIATE_UNICODE
    | NTLMSSP_REQUEST_TARGET
    | NTLMSSP_NEGOTIATE_NTLM
    | NTLMSSP_NEGOTIATE_ALWAYS_SIGN
    | NTLMSSP_NEGOTIATE_EXTENDED_SESSIONSECURITY
    | NTLMSSP_NEGOTIATE_TARGET_INFO
    | NTLMSSP_NEGOTIATE_VERSION
    | NTLMSSP_NEGOTIATE_128
    | NTLMSSP_NEGOTIATE_56
)
NTLM_VERSION_BYTES = struct.pack("<BBHBBBB", 10, 0, 19041, 0, 0, 0, 15)


def ntowfv2(password: str, user: str, domain: str) -> bytes:
    nt_hash = md4_digest(password.encode("utf-16-le"))
    identity = (user.upper() + domain).encode("utf-16-le")
    return hmac.new(nt_hash, identity, hashlib.md5).digest()


def build_ntlm_type1(flags: int = NTLM_CLIENT_FLAGS) -> bytes:
    return b"NTLMSSP\x00" + struct.pack("<II", 1, flags) + (b"\x00" * 16) + NTLM_VERSION_BYTES


def parse_av_pairs(raw: bytes) -> list[tuple[int, bytes]]:
    pairs: list[tuple[int, bytes]] = []
    pos = 0
    while pos + 4 <= len(raw):
        avid, avlen = struct.unpack_from("<HH", raw, pos)
        pos += 4
        val = raw[pos : pos + avlen]
        pos += avlen
        if avid == 0:
            break
        pairs.append((avid, val))
    return pairs


def encode_av_pairs(pairs: list[tuple[int, bytes]]) -> bytes:
    out = bytearray()
    for avid, val in pairs:
        out.extend(struct.pack("<HH", avid, len(val)))
        out.extend(val)
    out.extend(struct.pack("<HH", 0, 0))
    return bytes(out)


def build_ntlm_type3(
    type1_bytes: bytes,
    type2_bytes: bytes,
    user: str,
    password: str,
    domain: str,
    workstation: str = "",
    target_spn: Optional[str] = None,
    cbt_md5: Optional[bytes] = None,
    client_challenge: Optional[bytes] = None,
    current_filetime: Optional[int] = None,
) -> bytes:
    """Build [MS-NLMP] NTLMv2 Type 3 AUTHENTICATE_MESSAGE with MIC + EPA CBT."""
    if len(type2_bytes) < 32 or type2_bytes[:8] != b"NTLMSSP\x00":
        raise TumMailError("AUTH_PROTOCOL", "Invalid NTLM Type 2 challenge from server.")
    msg_type = struct.unpack_from("<I", type2_bytes, 8)[0]
    if msg_type != 2:
        raise TumMailError("AUTH_PROTOCOL", f"Expected NTLM Type 2, got Type {msg_type}.")

    server_flags = struct.unpack_from("<I", type2_bytes, 20)[0]
    server_challenge = type2_bytes[24:32]

    av_pairs: list[tuple[int, bytes]] = []
    if (server_flags & NTLMSSP_NEGOTIATE_TARGET_INFO) and len(type2_bytes) >= 48:
        tinfo_len, _, tinfo_off = struct.unpack_from("<HHI", type2_bytes, 40)
        if tinfo_len > 0 and tinfo_off + tinfo_len <= len(type2_bytes):
            av_pairs = parse_av_pairs(type2_bytes[tinfo_off : tinfo_off + tinfo_len])

    ts_val: Optional[bytes] = None
    existing_av_flags = 0
    filtered_pairs: list[tuple[int, bytes]] = []
    for avid, val in av_pairs:
        if avid == 0x0007 and len(val) == 8:
            ts_val = val
            filtered_pairs.append((avid, val))
        elif avid == 0x0006 and len(val) == 4:
            existing_av_flags = struct.unpack("<I", val)[0]
        else:
            filtered_pairs.append((avid, val))

    has_server_timestamp = ts_val is not None
    if has_server_timestamp:
        timestamp = ts_val  # type: ignore[assignment]
        # Per [MS-NLMP] 3.3.2, set MsvAvFlags bit 0x2 when computing MIC
        filtered_pairs.append((0x0006, struct.pack("<I", existing_av_flags | 0x00000002)))
    else:
        if current_filetime is None:
            current_filetime = int(time.time() * 10_000_000) + 116444736000000000
        timestamp = struct.pack("<Q", current_filetime)
        if existing_av_flags:
            filtered_pairs.append((0x0006, struct.pack("<I", existing_av_flags)))

    existing_ids = {avid for avid, _ in filtered_pairs}
    if target_spn and 0x0009 not in existing_ids:
        filtered_pairs.append((0x0009, target_spn.encode("utf-16-le")))
    if cbt_md5 is not None and 0x000A not in existing_ids:
        filtered_pairs.append((0x000A, cbt_md5))

    target_info_bytes = encode_av_pairs(filtered_pairs)
    if client_challenge is None:
        client_challenge = os.urandom(8)
    if len(client_challenge) != 8:
        raise ValueError("client_challenge must be 8 bytes")

    response_key_nt = ntowfv2(password, user, domain)
    temp = (
        struct.pack("<BBHI", 1, 1, 0, 0)
        + timestamp
        + client_challenge
        + struct.pack("<I", 0)
        + target_info_bytes
        + struct.pack("<I", 0)
    )
    nt_proof_str = hmac.new(response_key_nt, server_challenge + temp, hashlib.md5).digest()
    nt_response = nt_proof_str + temp
    if has_server_timestamp:
        lm_response = b"\x00" * 24
    else:
        lm_response = (
            hmac.new(response_key_nt, server_challenge + client_challenge, hashlib.md5).digest()
            + client_challenge
        )
    session_base_key = hmac.new(response_key_nt, nt_proof_str, hashlib.md5).digest()

    neg_flags = (server_flags & NTLM_CLIENT_FLAGS) | NTLMSSP_NEGOTIATE_UNICODE | NTLMSSP_NEGOTIATE_NTLM | NTLMSSP_NEGOTIATE_VERSION
    if server_flags & NTLMSSP_NEGOTIATE_EXTENDED_SESSIONSECURITY:
        neg_flags |= NTLMSSP_NEGOTIATE_EXTENDED_SESSIONSECURITY

    domain_b = domain.encode("utf-16-le")
    user_b = user.encode("utf-16-le")
    ws_b = workstation.encode("utf-16-le")
    enc_sess_b = b""

    header_len = 88  # 64 fixed + 8 Version + 16 MIC
    off_domain = header_len
    off_user = off_domain + len(domain_b)
    off_ws = off_user + len(user_b)
    off_lm = off_ws + len(ws_b)
    off_nt = off_lm + len(lm_response)
    off_sess = off_nt + len(nt_response)

    def _secbuf(length: int, off: int) -> bytes:
        return struct.pack("<HHI", length, length, off)

    msg = bytearray(
        b"NTLMSSP\x00"
        + struct.pack("<I", 3)
        + _secbuf(len(lm_response), off_lm)
        + _secbuf(len(nt_response), off_nt)
        + _secbuf(len(domain_b), off_domain)
        + _secbuf(len(user_b), off_user)
        + _secbuf(len(ws_b), off_ws)
        + _secbuf(len(enc_sess_b), off_sess)
        + struct.pack("<I", neg_flags)
        + NTLM_VERSION_BYTES
        + (b"\x00" * 16)
        + domain_b
        + user_b
        + ws_b
        + lm_response
        + nt_response
        + enc_sess_b
    )

    if has_server_timestamp:
        mic = hmac.new(session_base_key, type1_bytes + type2_bytes + bytes(msg), hashlib.md5).digest()
        msg[72:88] = mic

    return bytes(msg)


# --------------------------------------------------------------------- Credentials & Lockout Guard

def normalize_username(raw_user: str, default_domain: str = DEFAULT_DOMAIN) -> tuple[str, str]:
    u = raw_user.strip()
    if "\\" in u:
        dom, usr = u.split("\\", 1)
        return usr.strip(), (dom.strip() or default_domain).upper()
    return u, default_domain.upper()


def credential_fingerprint(server: str, domain: str, user: str, password: str) -> str:
    payload = f"tum-mail-v2|{server.strip().lower()}|{domain.strip().upper()}|{user.strip().lower()}|{password}"
    return hashlib.sha256(payload.encode("utf-8")).hexdigest()


def get_block_file() -> Path:
    return get_cache_dir() / "auth-blocked.json"


def read_auth_block() -> Optional[dict]:
    bf = get_block_file()
    if not bf.exists():
        return None
    try:
        data = json.loads(bf.read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else None
    except Exception:
        return None


def write_auth_block(fingerprint: str, user: str, server: str) -> None:
    bf = get_block_file()
    payload = {
        "blocked_fingerprint": fingerprint,
        "user": user,
        "server": server,
        "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }
    _atomic_write_text(bf, json.dumps(payload, indent=2) + "\n", mode=0o600)


def clear_auth_block() -> None:
    bf = get_block_file()
    try:
        if bf.exists():
            bf.unlink()
    except Exception:
        pass


# Windows Credential Manager (ctypes, zero dependencies)
def _win_cred_target(ews_url: str) -> str:
    return f"tum-mail:{ews_url.strip().lower()}"


class _CREDENTIALW(ctypes.Structure):
    _fields_ = [
        ("Flags", ctypes.wintypes.DWORD),
        ("Type", ctypes.wintypes.DWORD),
        ("TargetName", ctypes.wintypes.LPWSTR),
        ("Comment", ctypes.wintypes.LPWSTR),
        ("LastWritten", ctypes.wintypes.FILETIME),
        ("CredentialBlobSize", ctypes.wintypes.DWORD),
        ("CredentialBlob", ctypes.POINTER(ctypes.c_ubyte)),
        ("Persist", ctypes.wintypes.DWORD),
        ("AttributeCount", ctypes.wintypes.DWORD),
        ("Attributes", ctypes.c_void_p),
        ("TargetAlias", ctypes.wintypes.LPWSTR),
        ("UserName", ctypes.wintypes.LPWSTR),
    ]


def _win_cred_read(target: str) -> Optional[tuple[str, str]]:
    if platform.system() != "Windows":
        return None
    advapi = ctypes.windll.advapi32  # type: ignore[attr-defined]
    advapi.CredReadW.argtypes = [ctypes.wintypes.LPCWSTR, ctypes.wintypes.DWORD, ctypes.wintypes.DWORD, ctypes.POINTER(ctypes.POINTER(_CREDENTIALW))]
    advapi.CredReadW.restype = ctypes.wintypes.BOOL
    advapi.CredFree.argtypes = [ctypes.c_void_p]

    pcred = ctypes.POINTER(_CREDENTIALW)()
    ok = advapi.CredReadW(target, 1, 0, ctypes.byref(pcred))
    if not ok:
        return None
    try:
        cred = pcred.contents
        user = cred.UserName or ""
        blob_bytes = bytes(cred.CredentialBlob[: cred.CredentialBlobSize])
        password = blob_bytes.decode("utf-16-le")
        return user, password
    finally:
        advapi.CredFree(pcred)


def _win_cred_write(target: str, user: str, password: str) -> None:
    advapi = ctypes.windll.advapi32  # type: ignore[attr-defined]
    advapi.CredWriteW.argtypes = [ctypes.POINTER(_CREDENTIALW), ctypes.wintypes.DWORD]
    advapi.CredWriteW.restype = ctypes.wintypes.BOOL

    blob = password.encode("utf-16-le")
    buf = (ctypes.c_ubyte * len(blob)).from_buffer_copy(blob)
    cred = _CREDENTIALW()
    cred.Flags = 0
    cred.Type = 1  # CRED_TYPE_GENERIC
    cred.TargetName = target
    cred.Comment = "TUM Mail (EWS)"
    cred.CredentialBlobSize = len(blob)
    cred.CredentialBlob = ctypes.cast(buf, ctypes.POINTER(ctypes.c_ubyte))
    cred.Persist = 2  # CRED_PERSIST_LOCAL_MACHINE
    cred.UserName = user
    if not advapi.CredWriteW(ctypes.byref(cred), 0):
        raise ctypes.WinError()


def _win_cred_delete(target: str) -> bool:
    if platform.system() != "Windows":
        return False
    advapi = ctypes.windll.advapi32  # type: ignore[attr-defined]
    advapi.CredDeleteW.argtypes = [ctypes.wintypes.LPCWSTR, ctypes.wintypes.DWORD, ctypes.wintypes.DWORD]
    advapi.CredDeleteW.restype = ctypes.wintypes.BOOL
    return bool(advapi.CredDeleteW(target, 1, 0))


# macOS Keychain via /usr/bin/security (password piped via stdin, never argv)
def _mac_escape(val: str) -> str:
    return val.replace("\\", "\\\\").replace('"', '\\"')


def _mac_keychain_read(ews_url: str) -> Optional[tuple[str, str]]:
    if platform.system() != "Darwin" or not shutil.which("security"):
        return None
    svc = _win_cred_target(ews_url)
    info = subprocess.run(
        ["security", "find-generic-password", "-s", svc],
        capture_output=True,
        text=True,
    )
    if info.returncode != 0:
        return None
    m = re.search(r'"acct"<blob>="([^"]+)"', info.stdout)
    if not m:
        return None
    user = m.group(1)
    pw_proc = subprocess.run(
        ["security", "find-generic-password", "-s", svc, "-a", user, "-w"],
        capture_output=True,
        text=True,
    )
    if pw_proc.returncode != 0:
        return None
    return user, pw_proc.stdout.rstrip("\r\n")


def _mac_keychain_write(ews_url: str, user: str, password: str) -> None:
    svc = _win_cred_target(ews_url)
    cmd_line = f'add-generic-password -U -s "{_mac_escape(svc)}" -a "{_mac_escape(user)}" -w "{_mac_escape(password)}"\n'
    proc = subprocess.run(["security", "-i"], input=cmd_line, capture_output=True, text=True)
    if proc.returncode != 0:
        raise TumMailError("KEYCHAIN_ERROR", proc.stderr.strip() or "Failed to store credential in macOS Keychain.")


def _mac_keychain_delete(ews_url: str) -> bool:
    if platform.system() != "Darwin" or not shutil.which("security"):
        return False
    svc = _win_cred_target(ews_url)
    proc = subprocess.run(["security", "delete-generic-password", "-s", svc], capture_output=True, text=True)
    return proc.returncode == 0


# Linux secret-tool (libsecret)
def _linux_secret_read(ews_url: str) -> Optional[tuple[str, str]]:
    if not shutil.which("secret-tool"):
        return None
    cfg = load_config()
    user = (cfg.get("username") or "").strip()
    pw_proc = subprocess.run(
        ["secret-tool", "lookup", "service", "tum-mail", "server", ews_url.strip().lower()],
        capture_output=True,
        text=True,
    )
    if pw_proc.returncode != 0 or not pw_proc.stdout:
        return None
    pw = pw_proc.stdout.rstrip("\r\n")
    if not user:
        return None
    return user, pw


def _linux_secret_write(ews_url: str, user: str, password: str) -> None:
    proc = subprocess.run(
        [
            "secret-tool",
            "store",
            "--label=TUM Mail (EWS)",
            "service",
            "tum-mail",
            "server",
            ews_url.strip().lower(),
            "user",
            user,
        ],
        input=password,
        capture_output=True,
        text=True,
    )
    if proc.returncode != 0:
        raise TumMailError("SECRET_TOOL_ERROR", proc.stderr.strip() or "secret-tool failed to store credential.")


def _linux_secret_delete(ews_url: str) -> bool:
    if not shutil.which("secret-tool"):
        return False
    proc = subprocess.run(
        ["secret-tool", "clear", "service", "tum-mail", "server", ews_url.strip().lower()],
        capture_output=True,
        text=True,
    )
    return proc.returncode == 0


def _file_cred_path() -> Path:
    return get_app_dir() / "credentials.json"


def _file_cred_read() -> Optional[tuple[str, str]]:
    p = _file_cred_path()
    if not p.exists():
        return None
    try:
        data = json.loads(p.read_text(encoding="utf-8"))
        u = str(data.get("username") or "").strip()
        pw = str(data.get("password") or "")
        if u and pw:
            return u, pw
    except Exception:
        return None
    return None


def _file_cred_write(ews_url: str, user: str, password: str) -> None:
    payload = {"username": user, "password": password, "ews": ews_url}
    _atomic_write_text(_file_cred_path(), json.dumps(payload, indent=2) + "\n", mode=0o600)


def _file_cred_delete() -> bool:
    p = _file_cred_path()
    if p.exists():
        p.unlink()
        return True
    return False


def choose_backend(requested: str = "auto") -> str:
    req = (requested or "auto").strip().lower()
    if req != "auto":
        return req
    sys_name = platform.system()
    if sys_name == "Windows":
        return "credman"
    if sys_name == "Darwin" and shutil.which("security"):
        return "keychain"
    if sys_name == "Linux" and shutil.which("secret-tool") and (os.environ.get("DBUS_SESSION_BUS_ADDRESS") or os.environ.get("DISPLAY")):
        return "secret-tool"
    return "file"


def save_credentials(ews_url: str, user: str, password: str, backend: str = "auto") -> str:
    chosen = choose_backend(backend)
    if chosen == "credman":
        _win_cred_write(_win_cred_target(ews_url), user, password)
    elif chosen == "keychain":
        _mac_keychain_write(ews_url, user, password)
    elif chosen == "secret-tool":
        _linux_secret_write(ews_url, user, password)
    elif chosen == "file":
        _file_cred_write(ews_url, user, password)
    else:
        raise TumMailError("INVALID_BACKEND", f"Unsupported credential backend '{chosen}'.")

    cfg = load_config()
    cfg["username"] = user
    cfg["backend"] = chosen
    cfg.setdefault("ews", ews_url)
    save_config(cfg)
    return chosen


def load_credentials(ews_url: str, domain: str) -> tuple[str, str, str, str]:
    """Return (user, password, domain, source_backend)."""
    env_u = os.environ.get("TUM_MAIL_USER", "").strip()
    env_p = os.environ.get("TUM_MAIL_PASSWORD", "")
    if env_u and env_p:
        u, d = normalize_username(env_u, domain)
        return u, env_p, d, "env"

    cfg = load_config()
    pref = (cfg.get("backend") or "auto").strip().lower()
    readers = []
    if pref == "credman":
        readers = [("credman", lambda: _win_cred_read(_win_cred_target(ews_url))), ("file", _file_cred_read)]
    elif pref == "keychain":
        readers = [("keychain", lambda: _mac_keychain_read(ews_url)), ("file", _file_cred_read)]
    elif pref == "secret-tool":
        readers = [("secret-tool", lambda: _linux_secret_read(ews_url)), ("file", _file_cred_read)]
    elif pref == "file":
        readers = [("file", _file_cred_read)]
    else:
        readers = [
            ("credman", lambda: _win_cred_read(_win_cred_target(ews_url))),
            ("keychain", lambda: _mac_keychain_read(ews_url)),
            ("secret-tool", lambda: _linux_secret_read(ews_url)),
            ("file", _file_cred_read),
        ]

    for bname, fn in readers:
        pair = fn()
        if pair:
            u, d = normalize_username(pair[0], domain)
            return u, pair[1], d, bname

    raise TumMailError(
        "NO_CREDENTIAL",
        "No stored credentials found. Run 'tummail auth setup' in your own terminal to store your TUM-ID and password in the OS keyring.",
    )


def clear_credentials(ews_url: str) -> dict:
    removed = []
    if _win_cred_delete(_win_cred_target(ews_url)):
        removed.append("credman")
    if _mac_keychain_delete(ews_url):
        removed.append("keychain")
    if _linux_secret_delete(ews_url):
        removed.append("secret-tool")
    if _file_cred_delete():
        removed.append("file")
    clear_auth_block()
    return {"cleared": removed}


# --------------------------------------------------------------------- Ref Cache

class RefStore:
    def __init__(self, path: Optional[Path] = None) -> None:
        self.path = path or (get_cache_dir() / "refs.json")
        self._map: Optional[dict[str, str]] = None

    def _load(self) -> dict[str, str]:
        if self._map is not None:
            return self._map
        data: dict[str, str] = {}
        if self.path.exists():
            try:
                raw = json.loads(self.path.read_text(encoding="utf-8"))
                if isinstance(raw, dict):
                    data = {str(k): str(v) for k, v in raw.items()}
            except Exception:
                data = {}
        self._map = data
        return self._map

    def _save(self) -> None:
        m = self._load()
        while len(m) > MAX_REF_CACHE:
            oldest = next(iter(m))
            del m[oldest]
        _atomic_write_text(self.path, json.dumps(m, separators=(",", ":")) + "\n", mode=0o600)

    def get_ref(self, ews_id: str) -> str:
        if not ews_id:
            return ""
        m = self._load()
        digest = hashlib.sha1(ews_id.encode("ascii", errors="ignore")).hexdigest()
        for length in (10, 14, 20):
            ref = "m" + digest[:length]
            if ref in m:
                if m[ref] == ews_id:
                    return ref
                continue
            m[ref] = ews_id
            try:
                self._save()
            except Exception:
                pass
            return ref
        return ews_id

    def resolve(self, ref_or_id: str) -> str:
        s = ref_or_id.strip()
        if re.fullmatch(r"m[0-9a-f]{10,20}", s):
            m = self._load()
            if s in m:
                return m[s]
            raise TumMailError(
                "UNKNOWN_REF",
                f"Unknown ref '{s}' (not in cache). List or get the message again to obtain a fresh ref.",
            )
        return s

    def expand(self, ids: Optional[list[str]]) -> list[str]:
        if not ids:
            raise TumMailError("MISSING_ID", "This action requires --id <ref>[,<ref>...].")
        out: list[str] = []
        for item in ids:
            for part in str(item).split(","):
                part = part.strip()
                if part:
                    out.append(self.resolve(part))
        if not out:
            raise TumMailError("MISSING_ID", "This action requires --id <ref>[,<ref>...].")
        return out


# --------------------------------------------------------------------- XML & Format Helpers

_ILLEGAL_XML_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def sanitize_xml_text(s: str) -> str:
    return _ILLEGAL_XML_RE.sub("", s)


def esc(s: Optional[str]) -> str:
    if s is None:
        return ""
    return xml_escape(sanitize_xml_text(str(s)), {'"': "&quot;", "'": "&apos;"})


def safe_parse_xml(raw_xml: str) -> ET.Element:
    head = raw_xml[:4096].upper()
    if "<!DOCTYPE" in head or "<!ENTITY" in head:
        raise TumMailError("UNSAFE_XML", "Rejected XML payload containing DOCTYPE or ENTITY declarations.")
    return ET.fromstring(raw_xml)


def xml_find(node: Optional[ET.Element], xpath: str) -> Optional[ET.Element]:
    if node is None:
        return None
    return node.find(xpath, NS)


def xml_findall(node: Optional[ET.Element], xpath: str) -> list[ET.Element]:
    if node is None:
        return []
    return node.findall(xpath, NS)


def xml_text(node: Optional[ET.Element], xpath: str) -> Optional[str]:
    el = xml_find(node, xpath)
    return el.text if el is not None else None


def xml_attr(node: Optional[ET.Element], xpath: str, attr: str) -> Optional[str]:
    el = xml_find(node, xpath)
    if el is not None:
        return el.attrib.get(attr)
    return None


def trunc(s: Optional[str], limit: int) -> Optional[str]:
    if s is None or limit <= 0 or len(s) <= limit:
        return s
    return s[:limit] + " ...[truncated]"


def fmt_local_dt(iso_str: Optional[str]) -> Optional[str]:
    if not iso_str:
        return None
    s = iso_str.strip()
    if s.endswith("Z"):
        s = s[:-1] + "+00:00"
    try:
        dt = datetime.fromisoformat(s)
        if dt.tzinfo is None:
            dt = dt.replace(tzinfo=timezone.utc)
        return dt.astimezone().strftime("%Y-%m-%d %H:%M")
    except Exception:
        return iso_str


def parse_ews_dt(iso_str: str) -> datetime:
    s = iso_str.strip()
    if s.endswith("Z"):
        s = s[:-1] + "+00:00"
    dt = datetime.fromisoformat(s)
    if dt.tzinfo is None:
        dt = dt.replace(tzinfo=timezone.utc)
    return dt.astimezone()


def to_utc_iso(dt: datetime) -> str:
    if dt.tzinfo is None:
        dt = dt.astimezone()
    return dt.astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def parse_local_time(spec: str) -> datetime:
    s = spec.strip()
    m = re.fullmatch(r"\+(\d+)\s*([mhd])", s)
    if m:
        num = int(m.group(1))
        unit = m.group(2)
        now = datetime.now().astimezone()
        if unit == "m":
            return now + timedelta(minutes=num)
        if unit == "h":
            return now + timedelta(hours=num)
        return now + timedelta(days=num)

    for fmt in ("%Y-%m-%d %H:%M", "%Y-%m-%dT%H:%M", "%Y-%m-%d %H:%M:%S", "%Y-%m-%dT%H:%M:%S", "%Y-%m-%d"):
        try:
            naive = datetime.strptime(s, fmt)
            return naive.replace(tzinfo=datetime.now().astimezone().tzinfo)
        except ValueError:
            continue
    raise TumMailError(
        "INVALID_TIME",
        f"Cannot parse time '{spec}'. Use 'YYYY-MM-DD HH:MM' (local time) or relative '+30m' / '+2h' / '+1d'.",
    )


def fmt_addr(name: Optional[str], email: Optional[str]) -> Optional[str]:
    if email and email.startswith("/"):
        email = None  # Legacy X.500 DN
    if name and email and name != email:
        return f"{name} <{email}>"
    return email or name


def addr_list(node: ET.Element, xpath: str) -> list[str]:
    out: list[str] = []
    for mb in xml_findall(node, xpath):
        a = fmt_addr(xml_text(mb, "t:Name"), xml_text(mb, "t:EmailAddress"))
        if a:
            out.append(a)
    return out


_RECIPIENT_RE = re.compile(
    r'"(?P<qn>[^"]*)"\s*<(?P<a1>[^<>\s]+@[^<>\s]+)>'
    r"|(?P<n>[^\"<>,;]*?)\s*<(?P<a2>[^<>\s]+@[^<>\s]+)>"
    r"|(?P<a3>[^\s,;<>\" ]+@[^\s,;<>\" ]+)"
)


def parse_recipients(spec: Optional[str]) -> list[dict[str, str]]:
    if spec is None or not spec.strip() or spec.strip() == "-":
        return []
    res: list[dict[str, str]] = []
    for m in _RECIPIENT_RE.finditer(spec):
        if m.group("a1"):
            res.append({"name": m.group("qn").strip(), "email": m.group("a1")})
        elif m.group("a2"):
            res.append({"name": m.group("n").strip(), "email": m.group("a2")})
        else:
            res.append({"name": "", "email": m.group("a3")})
    leftover = re.sub(r"[\s,;]", "", _RECIPIENT_RE.sub("", spec))
    if leftover:
        raise TumMailError(
            "INVALID_RECIPIENT",
            f"Cannot parse recipient text '{leftover}'. Provide e-mail addresses (look up people with: resolve --name ...).",
        )
    seen: set[str] = set()
    uniq: list[dict[str, str]] = []
    for r in res:
        if not re.fullmatch(r"[^@\s]+@[^@\s]+\.[A-Za-z]{2,}", r["email"]):
            raise TumMailError("INVALID_RECIPIENT", f"Invalid e-mail address: {r['email']}")
        key = r["email"].lower()
        if key not in seen:
            seen.add(key)
            uniq.append(r)
    return uniq


def mailbox_xml(tag: str, rcpts: list[dict[str, str]]) -> str:
    if not rcpts:
        return ""
    parts = [f"<t:{tag}>"]
    for r in rcpts:
        parts.append("<t:Mailbox>")
        if r.get("name"):
            parts.append(f"<t:Name>{esc(r['name'])}</t:Name>")
        parts.append(f"<t:EmailAddress>{esc(r['email'])}</t:EmailAddress></t:Mailbox>")
    parts.append(f"</t:{tag}>")
    return "".join(parts)


def text_to_html(text: str) -> str:
    clean = text.replace("\r\n", "\n").rstrip()
    encoded = html.escape(clean, quote=False)
    encoded = re.sub(r'(https?://[^\s<]*[^\s<\.,;:!?\)\]])', r'<a href="\1">\1</a>', encoded)
    encoded = encoded.replace("\n", "<br>")
    return (
        '<div style="font-family:Calibri,Arial,Helvetica,sans-serif;font-size:11pt;color:#000000">'
        + encoded
        + "</div>"
    )


def safe_filename(name: str) -> str:
    cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", (name or "").strip())
    cleaned = cleaned.lstrip(".")
    return cleaned or "attachment"


# --------------------------------------------------------------------- EWS Transport

class EwsClient:
    """Keep-alive HTTPS/HTTP EWS client with pure-Python NTLMv2 + EPA CBT."""

    def __init__(
        self,
        ews_url: str,
        user: str,
        password: str,
        domain: str,
        win_tz: str,
        timeout: int = 120,
    ) -> None:
        self.ews_url = ews_url
        self.user = user
        self.password = password
        self.domain = domain
        self.win_tz = win_tz
        self.timeout = timeout

        parsed = urllib.parse.urlparse(ews_url)
        if parsed.scheme not in ("https", "http") or not parsed.hostname:
            raise TumMailError("INVALID_URL", f"Invalid EWS URL: {ews_url}")
        self.scheme = parsed.scheme
        self.host = parsed.hostname
        self.port = parsed.port or (443 if self.scheme == "https" else 80)
        self.path = parsed.path or "/EWS/Exchange.asmx"
        if parsed.query:
            self.path += "?" + parsed.query

        self.fingerprint = credential_fingerprint(ews_url, domain, user, password)
        self._conn: Optional[http.client.HTTPConnection] = None
        self._authenticated = False
        self._cbt_md5: Optional[bytes] = None

    def close(self) -> None:
        if self._conn is not None:
            try:
                self._conn.close()
            except Exception:
                pass
            self._conn = None
            self._authenticated = False
            self._cbt_md5 = None

    def _connect(self) -> http.client.HTTPConnection:
        self.close()
        if self.scheme == "https":
            ctx = ssl.create_default_context()
            conn: http.client.HTTPConnection = http.client.HTTPSConnection(
                self.host, self.port, timeout=self.timeout, context=ctx
            )
        else:
            conn = http.client.HTTPConnection(self.host, self.port, timeout=self.timeout)
        conn.connect()
        if self.scheme == "https" and isinstance(conn.sock, ssl.SSLSocket):
            der = conn.sock.getpeercert(binary_form=True)
            if der:
                self._cbt_md5 = compute_tls_server_end_point_cbt(der)
        self._conn = conn
        self._authenticated = False
        return conn

    def _check_block_guard(self) -> None:
        blk = read_auth_block()
        if blk and blk.get("blocked_fingerprint") == self.fingerprint:
            ts = blk.get("timestamp", "unknown time")
            raise TumMailError(
                "AUTH_BLOCKED",
                f"The stored credential was rejected (HTTP 401) at {ts}. To prevent an LRZ account lockout, "
                "no further login is attempted until you run 'tummail auth setup' with updated credentials.",
            )

    def _authenticate_connection(self, conn: http.client.HTTPConnection, soap_bytes: bytes) -> tuple[int, str]:
        type1 = build_ntlm_type1()
        t1_b64 = base64.b64encode(type1).decode("ascii")
        conn.request(
            "POST",
            self.path,
            body=b"",
            headers={
                "Host": self.host,
                "User-Agent": f"tummail/{VERSION}",
                "Content-Type": "text/xml; charset=utf-8",
                "Authorization": f"NTLM {t1_b64}",
                "Connection": "keep-alive",
            },
        )
        r1 = conn.getresponse()
        r1.read()
        if r1.status != 401:
            return r1.status, ""

        www_auth = r1.getheader("WWW-Authenticate") or ""
        t2_b64 = None
        for token in www_auth.split(","):
            tok = token.strip()
            if tok.startswith("NTLM "):
                t2_b64 = tok[5:].strip()
                break
        if not t2_b64:
            raise TumMailError("AUTH_PROTOCOL", f"Server returned 401 without NTLM challenge ({www_auth}).")

        type2 = base64.b64decode(t2_b64)
        type3 = build_ntlm_type3(
            type1_bytes=type1,
            type2_bytes=type2,
            user=self.user,
            password=self.password,
            domain=self.domain,
            workstation=socket.gethostname().split(".")[0][:15],
            target_spn=f"HTTP/{self.host}",
            cbt_md5=self._cbt_md5,
        )
        t3_b64 = base64.b64encode(type3).decode("ascii")
        conn.request(
            "POST",
            self.path,
            body=soap_bytes,
            headers={
                "Host": self.host,
                "User-Agent": f"tummail/{VERSION}",
                "Content-Type": "text/xml; charset=utf-8",
                "Authorization": f"NTLM {t3_b64}",
                "Connection": "keep-alive",
            },
        )
        r2 = conn.getresponse()
        body_txt = r2.read().decode("utf-8", errors="replace")
        if r2.status == 401:
            write_auth_block(self.fingerprint, self.user, self.ews_url)
            self.close()
            raise TumMailError(
                "AUTH_FAILED",
                "HTTP 401 after NTLMv2 authentication. Further logins with this credential are now blocked "
                "to protect your TUM-ID from an LRZ lockout. Run 'tummail auth setup' to renew your password.",
            )
        clear_auth_block()
        self._authenticated = True
        return r2.status, body_txt

    def _send_once(self, soap_bytes: bytes) -> tuple[int, str]:
        if self._conn is None:
            conn = self._connect()
            return self._authenticate_connection(conn, soap_bytes)

        if not self._authenticated:
            return self._authenticate_connection(self._conn, soap_bytes)

        # Reuse authenticated keep-alive connection
        try:
            self._conn.request(
                "POST",
                self.path,
                body=soap_bytes,
                headers={
                    "Host": self.host,
                    "User-Agent": f"tummail/{VERSION}",
                    "Content-Type": "text/xml; charset=utf-8",
                    "Connection": "keep-alive",
                },
            )
            resp = self._conn.getresponse()
            txt = resp.read().decode("utf-8", errors="replace")
            if resp.status == 401:
                # Reused connection lost auth context (NOT a Type 3 password rejection): reconnect once
                conn = self._connect()
                return self._authenticate_connection(conn, soap_bytes)
            return resp.status, txt
        except (http.client.HTTPException, OSError):
            conn = self._connect()
            return self._authenticate_connection(conn, soap_bytes)

    def invoke(self, inner_xml: str, allow: Optional[set[str]] = None) -> ET.Element:
        self._check_block_guard()
        allow_set = allow or set()
        m = re.match(r"^<m:(\w+)", inner_xml)
        op = m.group(1) if m else "Unknown"
        is_read = op in READ_OPS

        envelope = (
            '<?xml version="1.0" encoding="utf-8"?>'
            f'<soap:Envelope xmlns:soap="{NS_SOAP}" xmlns:t="{NST}" xmlns:m="{NSM}">'
            "<soap:Header>"
            '<t:RequestServerVersion Version="Exchange2016"/>'
            f'<t:TimeZoneContext><t:TimeZoneDefinition Id="{esc(self.win_tz)}"/></t:TimeZoneContext>'
            "</soap:Header>"
            f"<soap:Body>{inner_xml}</soap:Body>"
            "</soap:Envelope>"
        )
        soap_bytes = envelope.encode("utf-8")

        attempt = 0
        while True:
            attempt += 1
            can_retry = is_read and attempt < 3
            try:
                status, txt = self._send_once(soap_bytes)
            except TumMailError:
                raise
            except Exception as exc:
                self.close()
                if can_retry:
                    time.sleep(2 * attempt)
                    continue
                if op == "SendItem":
                    raise TumMailError(
                        "SEND_STATE_UNKNOWN",
                        f"Connection failed while sending ({exc}). Check Sent Items and 'scheduled' before acting; never resend blindly.",
                    )
                raise TumMailError("NETWORK", f"Cannot reach {self.ews_url} ({exc}).")

            try:
                doc = safe_parse_xml(txt)
            except TumMailError:
                raise
            except Exception:
                if can_retry and status >= 500:
                    time.sleep(2 * attempt)
                    continue
                if op == "SendItem":
                    raise TumMailError(
                        "SEND_STATE_UNKNOWN",
                        f"HTTP {status} with unreadable reply while sending. Check Sent Items and 'scheduled' before acting.",
                    )
                raise TumMailError("HTTP_ERROR", f"HTTP {status}, non-XML server response: {trunc(txt, 300)}")

            fault = doc.find(".//s:Fault", NS)
            if fault is not None:
                fs_el = fault.find("faultstring")
                fs = fs_el.text if fs_el is not None and fs_el.text else "SOAP Fault"
                if can_retry and re.search(r"busy|timeout|transient", fs, re.I):
                    time.sleep(2 * attempt)
                    continue
                raise TumMailError("EWS_FAULT", f"HTTP {status}: {fs}")

            retry_now = False
            for el in doc.iter():
                if el.attrib.get("ResponseClass") == "Error":
                    code = xml_text(el, "m:ResponseCode") or "ErrorUnknown"
                    if code in allow_set:
                        continue
                    if can_retry and code in TRANSIENT_ERRORS:
                        retry_now = True
                        break
                    msg = xml_text(el, "m:MessageText") or ""
                    if code in FRIENDLY_ERRORS:
                        msg = f"{FRIENDLY_ERRORS[code]} ({msg})"
                    raise TumMailError(f"EWS_ERROR_{code}", f"{code}: {msg}")
            if retry_now:
                time.sleep(2 * attempt)
                continue
            return doc


# --------------------------------------------------------------------- Mailbox Service

class MailService:
    def __init__(self, client: EwsClient, refs: RefStore, cfg: dict) -> None:
        self.client = client
        self.refs = refs
        self.cfg = cfg
        self._folders_cache: Optional[dict] = None

    @staticmethod
    def item_ids_xml(ids: list[str]) -> str:
        return "".join(f'<t:ItemId Id="{esc(i)}"/>' for i in ids)

    @staticmethod
    def props_xml(props: list[str]) -> str:
        return "".join(f'<t:FieldURI FieldURI="{p}"/>' for p in props)

    def get_change_key(self, item_id: str) -> str:
        doc = self.client.invoke(
            "<m:GetItem><m:ItemShape><t:BaseShape>IdOnly</t:BaseShape></m:ItemShape>"
            f"<m:ItemIds>{self.item_ids_xml([item_id])}</m:ItemIds></m:GetItem>"
        )
        ck = xml_attr(doc, ".//m:Items/*/t:ItemId", "ChangeKey")
        return ck or ""

    def get_all_folders(self) -> dict:
        if self._folders_cache is not None:
            return self._folders_cache
        dn = ["msgfolderroot", "inbox", "drafts", "sentitems", "deleteditems", "junkemail", "outbox"]
        doc = self.client.invoke(
            "<m:GetFolder><m:FolderShape><t:BaseShape>IdOnly</t:BaseShape></m:FolderShape>"
            "<m:FolderIds>"
            + "".join(f'<t:DistinguishedFolderId Id="{d}"/>' for d in dn)
            + "</m:FolderIds></m:GetFolder>"
        )
        fids = xml_findall(doc, ".//m:Folders/*/t:FolderId")
        wk: dict[str, str] = {}
        for idx, fid_el in enumerate(fids):
            if idx < len(dn):
                fid = fid_el.attrib.get("Id", "")
                if fid:
                    wk[fid] = dn[idx]
        root_id = fids[0].attrib.get("Id", "") if fids else ""

        doc2 = self.client.invoke(
            '<m:FindFolder Traversal="Deep"><m:FolderShape><t:BaseShape>IdOnly</t:BaseShape>'
            "<t:AdditionalProperties>"
            + self.props_xml(["folder:DisplayName", "folder:TotalCount", "folder:UnreadCount", "folder:FolderClass", "folder:ParentFolderId"])
            + "</t:AdditionalProperties></m:FolderShape>"
            '<m:ParentFolderIds><t:DistinguishedFolderId Id="msgfolderroot"/></m:ParentFolderIds>'
            "</m:FindFolder>"
        )
        fmap: dict[str, dict] = {}
        flist: list[dict] = []
        for f in xml_findall(doc2, ".//t:Folders/*"):
            fid = xml_attr(f, "t:FolderId", "Id") or ""
            obj = {
                "id": fid,
                "name": xml_text(f, "t:DisplayName") or "",
                "parent": xml_attr(f, "t:ParentFolderId", "Id") or "",
                "cls": xml_text(f, "t:FolderClass") or "",
                "total": int(xml_text(f, "t:TotalCount") or 0),
                "unread": int(xml_text(f, "t:UnreadCount") or 0),
                "path": "",
                "wk": wk.get(fid),
            }
            fmap[fid] = obj
            flist.append(obj)

        for obj in flist:
            parts: list[str] = []
            cur: Optional[dict] = obj
            for _ in range(25):
                if cur is None:
                    break
                parts.insert(0, cur["name"])
                if cur["parent"] == root_id:
                    break
                cur = fmap.get(cur["parent"])
            obj["path"] = "/".join(parts)

        self._folders_cache = {"list": flist, "map": fmap, "root": root_id, "wk": wk}
        return self._folders_cache

    def resolve_folder(self, spec: Optional[str]) -> dict:
        s = (spec or "inbox").strip()
        k = s.lower()
        if k in FOLDER_ALIASES:
            d = FOLDER_ALIASES[k]
            return {"xml": f'<t:DistinguishedFolderId Id="{d}"/>', "name": d, "dn": d}
        if len(s) > 60 and not re.search(r"[/\\ ]", s):
            return {"xml": f'<t:FolderId Id="{esc(s)}"/>', "name": s, "id": s}

        folders = self.get_all_folders()["list"]
        norm = s.replace("\\", "/").strip("/")
        hits = [f for f in folders if f["path"].lower() == norm.lower()]
        if not hits:
            hits = [f for f in folders if f["name"].lower() == norm.lower()]
        if not hits:
            hits = [f for f in folders if norm.lower() in f["path"].lower()]
        if len(hits) == 1:
            h = hits[0]
            return {"xml": f'<t:FolderId Id="{esc(h["id"])}"/>', "name": h["path"], "id": h["id"], "dn": h.get("wk")}
        if len(hits) > 1:
            names = " | ".join(h["path"] for h in hits)
            raise TumMailError("AMBIGUOUS_FOLDER", f"Folder '{spec}' is ambiguous: {names}")
        raise TumMailError("FOLDER_NOT_FOUND", f"Folder '{spec}' not found. Run 'folders' to inspect paths.")

    def _item_common(self, node: ET.Element, out: dict) -> None:
        fr = fmt_addr(xml_text(node, "t:From/t:Mailbox/t:Name"), xml_text(node, "t:From/t:Mailbox/t:EmailAddress"))
        if fr:
            out["from"] = fr
        subj = xml_text(node, "t:Subject")
        if subj is not None:
            out["subject"] = subj
        if xml_text(node, "t:IsRead") == "false":
            out["unread"] = True
        if xml_text(node, "t:IsDraft") == "true":
            out["draft"] = True
        fl = xml_text(node, "t:Flag/t:FlagStatus")
        if fl and fl != "NotFlagged":
            out["flag"] = fl
        cats = [c.text for c in xml_findall(node, "t:Categories/t:String") if c.text]
        if cats:
            out["labels"] = cats
        imp = xml_text(node, "t:Importance")
        if imp and imp != "Normal":
            out["importance"] = imp
        cls = xml_text(node, "t:ItemClass")
        if cls and cls != "IPM.Note":
            out["type"] = cls
        defer = xml_text(node, "t:ExtendedProperty/t:Value")
        if defer and out.get("draft"):
            out["sendAt"] = fmt_local_dt(defer)

    def _att_list(self, node: ET.Element) -> list[dict]:
        out: list[dict] = []
        for idx, att in enumerate(xml_findall(node, "t:Attachments/*"), start=1):
            entry: dict = {
                "i": idx,
                "name": xml_text(att, "t:Name") or f"attachment-{idx}",
                "size": int(xml_text(att, "t:Size") or 0),
                "type": xml_text(att, "t:ContentType") or "application/octet-stream",
            }
            if xml_text(att, "t:IsInline") == "true":
                entry["inline"] = True
            local = att.tag.split("}")[-1]
            if local == "ItemAttachment":
                entry["kind"] = "item"
            out.append(entry)
        return out

    def item_summary(self, node: ET.Element) -> dict:
        eid = xml_attr(node, "t:ItemId", "Id") or ""
        out: dict = {"ref": self.refs.get_ref(eid), "date": fmt_local_dt(xml_text(node, "t:DateTimeReceived"))}
        self._item_common(node, out)
        dt = xml_text(node, "t:DisplayTo")
        if dt:
            out["to"] = dt
        if xml_text(node, "t:HasAttachments") == "true":
            out["att"] = True
        pv = xml_text(node, "t:Preview")
        if pv:
            out["preview"] = trunc(re.sub(r"\s+", " ", pv).strip(), 140)
        return out

    def item_detail(self, node: ET.Element, max_chars: int, full: bool = False) -> dict:
        eid = xml_attr(node, "t:ItemId", "Id") or ""
        out: dict = {"ref": self.refs.get_ref(eid)}
        self._item_common(node, out)
        snd = fmt_addr(xml_text(node, "t:Sender/t:Mailbox/t:Name"), xml_text(node, "t:Sender/t:Mailbox/t:EmailAddress"))
        if snd and snd != out.get("from"):
            out["sender"] = snd
        for key, xp in (
            ("to", "t:ToRecipients/t:Mailbox"),
            ("cc", "t:CcRecipients/t:Mailbox"),
            ("bcc", "t:BccRecipients/t:Mailbox"),
            ("replyTo", "t:ReplyTo/t:Mailbox"),
        ):
            lst = addr_list(node, xp)
            if lst:
                out[key] = lst
        out["date"] = fmt_local_dt(xml_text(node, "t:DateTimeReceived"))
        sent = fmt_local_dt(xml_text(node, "t:DateTimeSent"))
        if sent and sent != out["date"]:
            out["sent"] = sent
        atts = self._att_list(node)
        if atts:
            out["attachments"] = atts
        if full:
            mid = xml_text(node, "t:InternetMessageId")
            if mid:
                out["messageId"] = mid
            out["id"] = eid
            cid = xml_attr(node, "t:ConversationId", "Id")
            if cid:
                out["conversationId"] = cid
        if xml_text(node, "t:InReplyTo"):
            out["isReply"] = True

        # Meeting / calendar details if present
        start = fmt_local_dt(xml_text(node, "t:Start"))
        end = fmt_local_dt(xml_text(node, "t:End"))
        loc = xml_text(node, "t:Location")
        org = fmt_addr(xml_text(node, "t:Organizer/t:Mailbox/t:Name"), xml_text(node, "t:Organizer/t:Mailbox/t:EmailAddress"))
        resp_type = xml_text(node, "t:MyResponseType")
        if any((start, end, loc, org, resp_type)):
            meeting: dict = {}
            if start:
                meeting["start"] = start
            if end:
                meeting["end"] = end
            if loc:
                meeting["location"] = loc
            if org:
                meeting["organizer"] = org
            if resp_type:
                meeting["myResponse"] = resp_type
            out["meeting"] = meeting

        body = xml_text(node, "t:Body")
        if body is not None:
            body_clean = body.replace("\r\n", "\n").strip()
            if len(body_clean) > max_chars:
                out["body"] = body_clean[:max_chars]
                out["bodyTruncated"] = len(body_clean)
            else:
                out["body"] = body_clean
        ub = xml_text(node, "t:UniqueBody")
        if ub is not None:
            out["uniqueBody"] = trunc(ub.replace("\r\n", "\n").strip(), max_chars)
        return out

    def get_items(
        self,
        ids: list[str],
        as_html: bool = False,
        with_unique: bool = False,
        prop_list: Optional[list[str]] = None,
    ) -> list[ET.Element]:
        props = list(prop_list or GET_PROPS)
        if with_unique and "item:UniqueBody" not in props:
            props.append("item:UniqueBody")
        bt = "HTML" if as_html else "Text"
        shape = f"<m:ItemShape><t:BaseShape>IdOnly</t:BaseShape><t:BodyType>{bt}</t:BodyType>"
        if with_unique:
            shape += f"<t:UniqueBodyType>{bt}</t:UniqueBodyType>"
        shape += f"<t:AdditionalProperties>{self.props_xml(props)}{DEFER_TAG_XML}</t:AdditionalProperties></m:ItemShape>"
        doc = self.client.invoke(f"<m:GetItem>{shape}<m:ItemIds>{self.item_ids_xml(ids)}</m:ItemIds></m:GetItem>")
        return xml_findall(doc, ".//m:Items/*")

    def find_items(
        self,
        folder_xmls: list[str],
        query: Optional[str],
        mx: int,
        offset: int,
        restriction: Optional[str],
    ) -> ET.Element:
        shape = f"<m:ItemShape><t:BaseShape>IdOnly</t:BaseShape><t:AdditionalProperties>{self.props_xml(LIST_PROPS)}{DEFER_TAG_XML}</t:AdditionalProperties></m:ItemShape>"
        view = f'<m:IndexedPageItemView MaxEntriesReturned="{mx}" Offset="{offset}" BasePoint="Beginning"/>'
        restr = f"<m:Restriction>{restriction}</m:Restriction>" if restriction else ""
        sort = '<m:SortOrder><t:FieldOrder Order="Descending"><t:FieldURI FieldURI="item:DateTimeReceived"/></t:FieldOrder></m:SortOrder>'
        qs = f"<m:QueryString>{esc(query)}</m:QueryString>" if query else ""
        return self.client.invoke(
            f'<m:FindItem Traversal="Shallow">{shape}{view}{restr}{sort}<m:ParentFolderIds>{"".join(folder_xmls)}</m:ParentFolderIds>{qs}</m:FindItem>'
        )

    @staticmethod
    def build_restriction(unread: bool = False, flagged: bool = False, has_att: bool = False, since: Optional[str] = None, before: Optional[str] = None) -> Optional[str]:
        clauses: list[str] = []
        if unread:
            clauses.append('<t:IsEqualTo><t:FieldURI FieldURI="message:IsRead"/><t:FieldURIOrConstant><t:Constant Value="false"/></t:FieldURIOrConstant></t:IsEqualTo>')
        if flagged:
            clauses.append('<t:IsEqualTo><t:ExtendedFieldURI PropertyTag="0x1090" PropertyType="Integer"/><t:FieldURIOrConstant><t:Constant Value="2"/></t:FieldURIOrConstant></t:IsEqualTo>')
        if has_att:
            clauses.append('<t:IsEqualTo><t:FieldURI FieldURI="item:HasAttachments"/><t:FieldURIOrConstant><t:Constant Value="true"/></t:FieldURIOrConstant></t:IsEqualTo>')
        if since:
            clauses.append(f'<t:IsGreaterThanOrEqualTo><t:FieldURI FieldURI="item:DateTimeReceived"/><t:FieldURIOrConstant><t:Constant Value="{to_utc_iso(parse_local_time(since))}"/></t:FieldURIOrConstant></t:IsGreaterThanOrEqualTo>')
        if before:
            clauses.append(f'<t:IsLessThan><t:FieldURI FieldURI="item:DateTimeReceived"/><t:FieldURIOrConstant><t:Constant Value="{to_utc_iso(parse_local_time(before))}"/></t:FieldURIOrConstant></t:IsLessThan>')
        if len(clauses) > 1:
            return f"<t:And>{''.join(clauses)}</t:And>"
        return clauses[0] if clauses else None

    @staticmethod
    def set_field(uri: str, inner_xml: str) -> str:
        return f'<t:SetItemField><t:FieldURI FieldURI="{uri}"/><t:Message>{inner_xml}</t:Message></t:SetItemField>'

    @staticmethod
    def append_field(uri: str, inner_xml: str) -> str:
        return f'<t:AppendToItemField><t:FieldURI FieldURI="{uri}"/><t:Message>{inner_xml}</t:Message></t:AppendToItemField>'

    @staticmethod
    def delete_field(uri: str) -> str:
        return f'<t:DeleteItemField><t:FieldURI FieldURI="{uri}"/></t:DeleteItemField>'

    def update_one(self, item_id: str, updates_xml: str, no_read_receipt: bool = False) -> None:
        sr = ' SuppressReadReceipts="true"' if no_read_receipt else ""
        self.client.invoke(
            f'<m:UpdateItem MessageDisposition="SaveOnly" ConflictResolution="AlwaysOverwrite"{sr}>'
            f"<m:ItemChanges><t:ItemChange>{self.item_ids_xml([item_id])}<t:Updates>{updates_xml}</t:Updates></t:ItemChange></m:ItemChanges>"
            "</m:UpdateItem>"
        )

    def add_attachments(self, item_id: str, paths: Optional[list[str]], force: bool = False) -> None:
        if not paths:
            return
        total_size = 0
        resolved: list[Path] = []
        for raw_p in paths:
            p = Path(raw_p).expanduser()
            if not p.is_file():
                raise TumMailError("ATTACHMENT_NOT_FOUND", f"Attachment not found: {raw_p}")
            total_size += p.stat().st_size
            resolved.append(p.resolve())
        if total_size > MAX_ATTACHMENT_BYTES and not force:
            mb = round(total_size / (1024 * 1024), 1)
            raise TumMailError(
                "ATTACHMENTS_TOO_LARGE",
                f"Attachments total {mb} MB (> 25 MB limit). Share a link (e.g., LRZ Sync+Share) instead, or pass --force.",
            )
        att_xml = []
        for p in resolved:
            ext = p.suffix.lower()
            ct = MIME_MAP.get(ext) or mimetypes.guess_type(p.name)[0] or "application/octet-stream"
            b64 = base64.b64encode(p.read_bytes()).decode("ascii")
            att_xml.append(
                f"<t:FileAttachment><t:Name>{esc(p.name)}</t:Name><t:ContentType>{esc(ct)}</t:ContentType><t:Content>{b64}</t:Content></t:FileAttachment>"
            )
        self.client.invoke(
            f'<m:CreateAttachment><m:ParentItemId Id="{esc(item_id)}"/><m:Attachments>{"".join(att_xml)}</m:Attachments></m:CreateAttachment>'
        )

    def remove_attachments(self, item_id: str, patterns: list[str]) -> None:
        node = self.get_items([item_id], prop_list=["item:Attachments"])[0]
        att_ids: list[str] = []
        for att in xml_findall(node, "t:Attachments/*"):
            aname = xml_text(att, "t:Name") or ""
            aid = xml_attr(att, "t:AttachmentId", "Id") or ""
            for pat in patterns:
                if fnmatch.fnmatchcase(aname.lower(), pat.lower()):
                    if aid and aid not in att_ids:
                        att_ids.append(aid)
        if not att_ids:
            raise TumMailError("ATTACHMENT_NOT_FOUND", f"No attachment matches: {', '.join(patterns)}")
        self.client.invoke(
            "<m:DeleteAttachment><m:AttachmentIds>"
            + "".join(f'<t:AttachmentId Id="{esc(aid)}"/>' for aid in att_ids)
            + "</m:AttachmentIds></m:DeleteAttachment>"
        )

    @staticmethod
    def extract_quote_tail(html_body: Optional[str]) -> Optional[str]:
        if not html_body:
            return None
        idx = html_body.find("divRplyFwdMsg")
        if idx < 0:
            return None
        start = html_body.rfind("<hr", 0, idx)
        app = html_body.rfind('<div id="appendonsend"', 0, idx)
        if app >= 0 and (start < 0 or app < start):
            start = app
        if start < 0:
            start = html_body.rfind("<div", 0, idx)
        if start < 0:
            return None
        end = html_body.rfind("</body>")
        if end < start:
            end = len(html_body)
        return html_body[start:end]

    @staticmethod
    def recipient_count(detail: dict) -> int:
        return sum(len(detail.get(k) or []) for k in ("to", "cc", "bcc"))

    def resolve_body_html(
        self,
        body: Optional[str],
        body_file: Optional[str],
        body_stdin: bool,
        as_html: bool,
        include_signature: bool = True,
    ) -> Optional[str]:
        text: Optional[str] = None
        is_html = as_html
        if body_stdin:
            text = sys.stdin.read()
        elif body_file:
            p = Path(body_file).expanduser()
            if not p.is_file():
                raise TumMailError("BODY_FILE_NOT_FOUND", f"Body file not found: {body_file}")
            text = p.read_text(encoding="utf-8")
            if p.suffix.lower() in (".html", ".htm"):
                is_html = True
        elif body is not None and body != "":
            text = body
        if text is None:
            return None
        if include_signature and not is_html:
            sig = (self.cfg.get("signature") or "").strip()
            if sig and sig not in text:
                text = text.rstrip() + "\n\n" + sig
        return text if is_html else text_to_html(text)

    # ----------------------------------------------------------------- Actions

    def whoami(self) -> dict:
        doc = self.client.invoke(
            f'<m:ResolveNames ReturnFullContactData="true" SearchScope="ActiveDirectory"><m:UnresolvedEntry>{esc(self.client.user)}</m:UnresolvedEntry></m:ResolveNames>',
            allow={"ErrorNameResolutionMultipleResults", "ErrorNameResolutionNoResults"},
        )
        mb = xml_find(doc, ".//t:Resolution/t:Mailbox")
        dn = xml_text(doc, ".//t:Resolution/t:Contact/t:DisplayName") or (xml_text(mb, "t:Name") if mb is not None else None)
        email = xml_text(mb, "t:EmailAddress") if mb is not None else None
        if dn or email:
            updated = False
            if dn and self.cfg.get("display_name") != dn:
                self.cfg["display_name"] = dn
                updated = True
            if email and self.cfg.get("email") != email:
                self.cfg["email"] = email
                updated = True
            if updated:
                try:
                    save_config(self.cfg)
                except Exception:
                    pass
        fx = self.client.invoke(
            "<m:GetFolder><m:FolderShape><t:BaseShape>Default</t:BaseShape></m:FolderShape><m:FolderIds>"
            + "".join(f'<t:DistinguishedFolderId Id="{d}"/>' for d in ("inbox", "drafts", "outbox", "sentitems", "junkemail"))
            + "</m:FolderIds></m:GetFolder>"
        )
        counts: dict = {}
        for f in xml_findall(fx, ".//m:Folders/*"):
            name = xml_text(f, "t:DisplayName") or "Folder"
            counts[name] = {
                "total": int(xml_text(f, "t:TotalCount") or 0),
                "unread": int(xml_text(f, "t:UnreadCount") or 0),
            }
        return {
            "ok": True,
            "user": self.client.user,
            "domain": self.client.domain,
            "name": dn,
            "email": email,
            "server": self.client.ews_url,
            "timeZone": self.client.win_tz,
            "folders": counts,
            "version": VERSION,
        }

    def folders(self, full: bool = False) -> dict:
        all_f = self.get_all_folders()["list"]
        rows = []
        for f in sorted(all_f, key=lambda x: x["path"]):
            if full or not f["cls"] or f["cls"].startswith("IPF.Note"):
                r: dict = {"path": f["path"], "total": f["total"], "unread": f["unread"]}
                if f.get("wk"):
                    r["wellKnown"] = f["wk"]
                if full:
                    r["class"] = f["cls"]
                rows.append(r)
        return {"ok": True, "count": len(rows), "folders": rows}

    def list_messages(
        self,
        folder: Optional[str] = None,
        query: Optional[str] = None,
        unread: bool = False,
        flagged: bool = False,
        has_attachments: bool = False,
        since: Optional[str] = None,
        before: Optional[str] = None,
        max_items: int = 20,
        offset: int = 0,
    ) -> dict:
        mx = max(1, min(max_items, 200))
        q = query
        restr = None
        if q:
            if unread:
                q += " isread:false"
            if flagged:
                q += " isflagged:true"
            if has_attachments:
                q += " hasattachments:true"
            if since:
                q += " received:>=" + parse_local_time(since).strftime("%Y-%m-%d")
            if before:
                q += " received:<" + parse_local_time(before).strftime("%Y-%m-%d")
        else:
            restr = self.build_restriction(unread=unread, flagged=flagged, has_att=has_attachments, since=since, before=before)

        if folder and folder.strip().lower() == "all":
            all_f = self.get_all_folders()["list"]
            targets = [f for f in all_f if f["cls"].startswith("IPF.Note") and f.get("wk") != "outbox" and f["total"] > 0]
            collected: list[dict] = []
            for fo in targets:
                doc = self.find_items([f'<t:FolderId Id="{esc(fo["id"])}"/>'], q, mx, 0, restr)
                for n in xml_findall(doc, ".//m:RootFolder/t:Items/*"):
                    s = self.item_summary(n)
                    s["folder"] = fo["path"]
                    collected.append(s)
            collected.sort(key=lambda x: x.get("date") or "", reverse=True)
            items = collected[:mx]
            return {"ok": True, "folder": "all", "query": q, "count": len(items), "items": items}

        fobj = self.resolve_folder(folder)
        doc = self.find_items([fobj["xml"]], q, mx, offset, restr)
        root = xml_find(doc, ".//m:RootFolder")
        items = [self.item_summary(n) for n in xml_findall(root, "t:Items/*")]
        total = int(root.attrib.get("TotalItemsInView", -1)) if root is not None else -1
        more = (root.attrib.get("IncludesLastItemInRange") != "true") if root is not None else False
        out: dict = {"ok": True, "folder": fobj["name"]}
        if total >= 0:
            out["total"] = total
        out.update({"offset": offset, "count": len(items), "more": more})
        if q:
            out["query"] = q
        out["items"] = items
        return out

    def triage(self, max_items: int = 30, days: int = 7) -> dict:
        since_dt = (datetime.now() - timedelta(days=max(1, days))).strftime("%Y-%m-%d")
        unread_res = self.list_messages(folder="inbox", unread=True, since=since_dt, max_items=max_items)
        flagged_res = self.list_messages(folder="inbox", flagged=True, max_items=min(max_items, 20))
        sched_res = self.scheduled()
        return {
            "ok": True,
            "windowDays": days,
            "unreadCount": unread_res.get("total", unread_res["count"]),
            "unread": unread_res["items"],
            "flaggedCount": flagged_res["count"],
            "flagged": flagged_res["items"],
            "scheduledCount": sched_res["count"],
            "scheduled": sched_res["items"],
        }

    def get_messages(self, ids: list[str], as_html: bool = False, unique: bool = False, max_chars: int = 20000, full: bool = False) -> dict:
        resolved = self.refs.expand(ids)
        mc = max_chars if max_chars > 0 else 20000
        # Include meeting properties if any fetched items turn out to be meeting requests
        props = list(GET_PROPS) + MEETING_PROPS
        nodes = self.get_items(resolved, as_html=as_html, with_unique=unique, prop_list=props)
        res = [self.item_detail(n, mc, full=full) for n in nodes]
        if len(res) == 1:
            return {"ok": True, "message": res[0]}
        return {"ok": True, "count": len(res), "messages": res}

    def thread(self, ids: list[str], max_items: int = 20, max_chars: int = 3000) -> dict:
        iid = self.refs.expand(ids)[0]
        mc = max_chars if max_chars > 0 else 3000
        n0 = self.get_items([iid], prop_list=["item:ConversationId", "item:Subject"])[0]
        cid = xml_attr(n0, "t:ConversationId", "Id")
        if not cid:
            raise TumMailError("NO_CONVERSATION", "Message has no conversation id.")
        props = [
            "item:Subject",
            "message:From",
            "message:ToRecipients",
            "message:CcRecipients",
            "item:DateTimeReceived",
            "message:IsRead",
            "item:HasAttachments",
            "item:Attachments",
            "item:IsDraft",
            "item:ItemClass",
            "item:UniqueBody",
            "item:Body",
        ]
        shape = (
            f"<m:ItemShape><t:BaseShape>IdOnly</t:BaseShape><t:BodyType>Text</t:BodyType><t:UniqueBodyType>Text</t:UniqueBodyType>"
            f"<t:AdditionalProperties>{self.props_xml(props)}</t:AdditionalProperties></m:ItemShape>"
        )
        doc = self.client.invoke(
            f"<m:GetConversationItems>{shape}<m:FoldersToIgnore><t:DistinguishedFolderId Id=\"deleteditems\"/></m:FoldersToIgnore>"
            f'<m:SortOrder>DateOrderAscending</m:SortOrder><m:Conversations><t:Conversation><t:ConversationId Id="{esc(cid)}"/></t:Conversation></m:Conversations></m:GetConversationItems>'
        )
        msgs: list[dict] = []
        for n in xml_findall(doc, ".//t:ConversationNode/t:Items/*"):
            eid = xml_attr(n, "t:ItemId", "Id") or ""
            o: dict = {"ref": self.refs.get_ref(eid), "date": fmt_local_dt(xml_text(n, "t:DateTimeReceived"))}
            self._item_common(n, o)
            o.pop("subject", None)
            for k, xp in (("to", "t:ToRecipients/t:Mailbox"), ("cc", "t:CcRecipients/t:Mailbox")):
                lst = addr_list(n, xp)
                if lst:
                    o[k] = lst
            atts = [a["name"] for a in self._att_list(n) if not a.get("inline")]
            if atts:
                o["attachments"] = atts
            ub = xml_text(n, "t:UniqueBody")
            if not ub or not ub.strip():
                ub = xml_text(n, "t:Body")
            if ub is not None:
                o["body"] = trunc(ub.replace("\r\n", "\n").strip(), mc)
            msgs.append(o)

        shown = msgs[-max_items:] if len(msgs) > max_items else msgs
        out: dict = {"ok": True, "subject": xml_text(n0, "t:Subject"), "count": len(msgs)}
        if len(shown) < len(msgs):
            out["note"] = f"Showing the newest {len(shown)} messages; raise --max to see older ones."
        out["messages"] = shown
        return out

    def download(
        self,
        ids: list[str],
        indices: Optional[list[int]] = None,
        name_pattern: Optional[str] = None,
        out_dir: Optional[str] = None,
        full: bool = False,
    ) -> dict:
        iid = self.refs.expand(ids)[0]
        node = self.get_items([iid], prop_list=["item:Subject", "item:Attachments"])[0]
        dest_dir = Path(out_dir).expanduser() if out_dir else get_default_download_dir(self.cfg)
        dest_dir.mkdir(parents=True, exist_ok=True)
        dest_dir = dest_dir.resolve()

        selected = []
        for idx, att in enumerate(xml_findall(node, "t:Attachments/*"), start=1):
            aname = xml_text(att, "t:Name") or f"attachment-{idx}"
            inline = xml_text(att, "t:IsInline") == "true"
            take = True
            if indices:
                take = idx in indices
            elif name_pattern:
                take = fnmatch.fnmatchcase(aname.lower(), name_pattern.lower())
            elif inline and not full:
                take = False
            if take:
                selected.append(
                    {
                        "i": idx,
                        "id": xml_attr(att, "t:AttachmentId", "Id") or "",
                        "name": aname,
                        "kind": att.tag.split("}")[-1],
                    }
                )
        if not selected:
            raise TumMailError("NO_MATCHING_ATTACHMENTS", "No matching attachments (inline images are skipped unless --full).")

        saved = []
        for item in selected:
            doc = self.client.invoke(
                "<m:GetAttachment><m:AttachmentShape><t:IncludeMimeContent>true</t:IncludeMimeContent></m:AttachmentShape>"
                f'<m:AttachmentIds><t:AttachmentId Id="{esc(item["id"])}"/></m:AttachmentIds></m:GetAttachment>'
            )
            fname = safe_filename(item["name"])
            if item["kind"] == "ItemAttachment":
                b64 = xml_text(doc, ".//t:ItemAttachment/*/t:MimeContent")
                if not fname.lower().endswith(".eml"):
                    fname += ".eml"
            else:
                b64 = xml_text(doc, ".//t:FileAttachment/t:Content")
            if not b64:
                continue
            target = dest_dir / fname
            counter = 1
            while target.exists():
                target = dest_dir / f"{Path(fname).stem} ({counter}){Path(fname).suffix}"
                counter += 1
            raw = base64.b64decode(b64)
            target.write_bytes(raw)
            saved.append({"i": item["i"], "path": str(target), "bytes": len(raw)})

        return {"ok": True, "status": "saved", "dir": str(dest_dir), "files": saved}

    def export_eml(self, ids: list[str], out_dir: Optional[str] = None) -> dict:
        resolved = self.refs.expand(ids)
        dest_dir = Path(out_dir).expanduser() if out_dir else get_default_download_dir(self.cfg)
        dest_dir.mkdir(parents=True, exist_ok=True)
        dest_dir = dest_dir.resolve()

        shape = "<m:ItemShape><t:BaseShape>IdOnly</t:BaseShape><t:IncludeMimeContent>true</t:IncludeMimeContent><t:AdditionalProperties><t:FieldURI FieldURI=\"item:Subject\"/></t:AdditionalProperties></m:ItemShape>"
        doc = self.client.invoke(f"<m:GetItem>{shape}<m:ItemIds>{self.item_ids_xml(resolved)}</m:ItemIds></m:GetItem>")
        saved = []
        for node in xml_findall(doc, ".//m:Items/*"):
            eid = xml_attr(node, "t:ItemId", "Id") or ""
            ref = self.refs.get_ref(eid)
            subj = xml_text(node, "t:Subject") or ref
            b64 = xml_text(node, "t:MimeContent")
            if not b64:
                continue
            fname = safe_filename(f"{subj[:60]}_{ref}") + ".eml"
            target = dest_dir / fname
            counter = 1
            while target.exists():
                target = dest_dir / f"{Path(fname).stem} ({counter}).eml"
                counter += 1
            raw = base64.b64decode(b64)
            target.write_bytes(raw)
            saved.append({"ref": ref, "path": str(target), "bytes": len(raw)})
        return {"ok": True, "status": "exported", "dir": str(dest_dir), "files": saved}

    def resolve(self, name: str, max_items: int = 20) -> dict:
        doc = self.client.invoke(
            f'<m:ResolveNames ReturnFullContactData="true" SearchScope="ActiveDirectoryContacts"><m:UnresolvedEntry>{esc(name)}</m:UnresolvedEntry></m:ResolveNames>',
            allow={"ErrorNameResolutionNoResults", "ErrorNameResolutionMultipleResults"},
        )
        lim = max(1, min(max_items, 50))
        people = []
        for res in xml_findall(doc, ".//t:Resolution")[:lim]:
            dn = xml_text(res, "t:Contact/t:DisplayName") or xml_text(res, "t:Mailbox/t:Name")
            entry: dict = {"name": dn, "email": xml_text(res, "t:Mailbox/t:EmailAddress")}
            for field, xp in (
                ("department", "t:Contact/t:Department"),
                ("title", "t:Contact/t:JobTitle"),
                ("company", "t:Contact/t:CompanyName"),
                ("office", "t:Contact/t:OfficeLocation"),
            ):
                val = xml_text(res, xp)
                if val:
                    entry[field] = val
            people.append(entry)
        return {"ok": True, "query": name, "count": len(people), "people": people}

    def labels(self) -> dict:
        doc = self.client.invoke(
            '<m:GetUserConfiguration><m:UserConfigurationName Name="CategoryList">'
            '<t:DistinguishedFolderId Id="calendar"/></m:UserConfigurationName>'
            "<m:UserConfigurationProperties>XmlData</m:UserConfigurationProperties></m:GetUserConfiguration>",
            allow={"ErrorItemNotFound"},
        )
        b64 = xml_text(doc, ".//t:XmlData")
        cats = []
        if b64:
            xml_txt = base64.b64decode(b64).decode("utf-8", errors="replace").lstrip("\ufeff")
            cx = safe_parse_xml(xml_txt)
            for c in cx.findall(".//category"):
                cats.append({"name": c.attrib.get("name"), "color": int(c.attrib.get("color", -1))})
        return {
            "ok": True,
            "count": len(cats),
            "labels": cats,
            "note": "Any new label name given to 'label --add' is applied directly (shown uncoloured in OWA).",
        }

    def _create_draft(
        self,
        subject: Optional[str],
        body_html: Optional[str],
        to_l: list[dict],
        cc_l: list[dict],
        bcc_l: list[dict],
        reply_to_l: list[dict],
        importance: Optional[str],
    ) -> str:
        parts = ["<t:Message>"]
        if subject:
            parts.append(f"<t:Subject>{esc(subject)}</t:Subject>")
        if body_html:
            parts.append(f'<t:Body BodyType="HTML">{esc(body_html)}</t:Body>')
        if importance:
            parts.append(f"<t:Importance>{esc(importance)}</t:Importance>")
        parts.append(mailbox_xml("ToRecipients", to_l))
        parts.append(mailbox_xml("CcRecipients", cc_l))
        parts.append(mailbox_xml("BccRecipients", bcc_l))
        parts.append(mailbox_xml("ReplyTo", reply_to_l))
        parts.append("</t:Message>")
        doc = self.client.invoke(
            '<m:CreateItem MessageDisposition="SaveOnly">'
            '<m:SavedItemFolderId><t:DistinguishedFolderId Id="drafts"/></m:SavedItemFolderId>'
            f"<m:Items>{''.join(parts)}</m:Items></m:CreateItem>"
        )
        nid = xml_attr(doc, ".//m:Items/*/t:ItemId", "Id")
        if not nid:
            raise TumMailError("CREATE_FAILED", "Server did not return a draft ItemId.")
        return nid

    def _create_response(self, kind: str, orig_id: str, body_html: Optional[str]) -> str:
        tag = {"reply": "ReplyToItem", "replyall": "ReplyAllToItem", "forward": "ForwardItem"}[kind]
        ck = self.get_change_key(orig_id)
        inner = f'<t:{tag}><t:ReferenceItemId Id="{esc(orig_id)}" ChangeKey="{esc(ck)}"/>'
        if body_html:
            inner += f'<t:NewBodyContent BodyType="HTML">{esc(body_html)}</t:NewBodyContent>'
        inner += f"</t:{tag}>"
        doc = self.client.invoke(
            '<m:CreateItem MessageDisposition="SaveOnly">'
            '<m:SavedItemFolderId><t:DistinguishedFolderId Id="drafts"/></m:SavedItemFolderId>'
            f"<m:Items>{inner}</m:Items></m:CreateItem>"
        )
        nid = xml_attr(doc, ".//m:Items/*/t:ItemId", "Id")
        if not nid:
            raise TumMailError("CREATE_FAILED", "Server did not return the id of the new reply/forward draft.")
        return nid

    def send_draft(self, did: str, at: Optional[str] = None, dry_run: bool = False) -> dict:
        node = self.get_items([did])[0]
        detail = self.item_detail(node, 600)
        if not detail.get("draft"):
            raise TumMailError("NOT_A_DRAFT", f"Item {detail['ref']} is not a draft (already sent or received); refusing to send.")
        if self.recipient_count(detail) == 0:
            raise TumMailError("NO_RECIPIENTS", "Draft has no recipients; refusing to send.")
        if detail.get("sendAt"):
            raise TumMailError(
                "ALREADY_SCHEDULED",
                f"Draft {detail['ref']} is already scheduled for {detail['sendAt']}. Unschedule it first to edit or reschedule.",
            )

        local_dt: Optional[datetime] = None
        if at:
            local_dt = parse_local_time(at)
            now = datetime.now().astimezone()
            if local_dt < now + timedelta(minutes=1):
                raise TumMailError("INVALID_SCHEDULE_TIME", f"--at '{at}' must be at least 1 minute in the future (now: {now.strftime('%Y-%m-%d %H:%M')}).")
            if local_dt > now + timedelta(days=60):
                raise TumMailError("INVALID_SCHEDULE_TIME", f"--at '{at}' is more than 60 days ahead.")

        summary: dict = {"ref": detail["ref"], "subject": detail.get("subject")}
        for k in ("to", "cc", "bcc"):
            if detail.get(k):
                summary[k] = detail[k]
        if detail.get("attachments"):
            summary["attachments"] = [a["name"] for a in detail["attachments"]]
        when = local_dt.strftime("%Y-%m-%d %H:%M") if local_dt else "now"

        if dry_run:
            return {
                "ok": True,
                "status": "dry_run",
                "sendAt": when,
                "timeZone": self.client.win_tz,
                "would_send": summary,
                "bodyPreview": trunc(detail.get("body"), 500),
            }

        if local_dt is not None:
            self.update_one(
                did,
                f"<t:SetItemField>{DEFER_TAG_XML}<t:Message><t:ExtendedProperty>{DEFER_TAG_XML}"
                f"<t:Value>{to_utc_iso(local_dt)}</t:Value></t:ExtendedProperty></t:Message></t:SetItemField>",
            )

        ck = self.get_change_key(did)
        self.client.invoke(
            f'<m:SendItem SaveItemToFolder="true"><m:ItemIds><t:ItemId Id="{esc(did)}" ChangeKey="{esc(ck)}"/></m:ItemIds>'
            '<m:SavedItemFolderId><t:DistinguishedFolderId Id="sentitems"/></m:SavedItemFolderId></m:SendItem>'
        )

        status = "sent"
        if local_dt is not None:
            vx = self.client.invoke(
                f"<m:GetItem><m:ItemShape><t:BaseShape>IdOnly</t:BaseShape><t:AdditionalProperties>{DEFER_TAG_XML}</t:AdditionalProperties></m:ItemShape>"
                f"<m:ItemIds>{self.item_ids_xml([did])}</m:ItemIds></m:GetItem>",
                allow={"ErrorItemNotFound"},
            )
            status = "scheduled" if xml_text(vx, ".//m:Items/*/t:ExtendedProperty/t:Value") else "sent_immediately_schedule_not_kept"

        return {"ok": True, "status": status, "sendAt": when, "timeZone": self.client.win_tz, "message": summary}

    def _finish_compose(self, new_id: str, send: bool, at: Optional[str], dry_run: bool) -> dict:
        if send or at or dry_run:
            return self.send_draft(new_id, at=at, dry_run=dry_run)
        node = self.get_items([new_id])[0]
        return {"ok": True, "status": "draft_saved", "draft": self.item_detail(node, 1500)}

    def draft(
        self,
        to: Optional[str],
        cc: Optional[str],
        bcc: Optional[str],
        reply_to: Optional[str],
        subject: Optional[str],
        body: Optional[str],
        body_file: Optional[str],
        body_stdin: bool,
        as_html: bool,
        attach: Optional[list[str]],
        importance: Optional[str],
        no_signature: bool,
        send: bool,
        at: Optional[str],
        dry_run: bool,
        force: bool,
    ) -> dict:
        to_l = parse_recipients(to)
        cc_l = parse_recipients(cc)
        bcc_l = parse_recipients(bcc)
        rt_l = parse_recipients(reply_to)
        bh = self.resolve_body_html(body, body_file, body_stdin, as_html, include_signature=not no_signature)
        if not subject and not bh:
            raise TumMailError("MISSING_CONTENT", "draft requires --subject and/or --body / --body-file / --body-stdin.")
        if (send or at) and (len(to_l) + len(cc_l) + len(bcc_l) == 0):
            raise TumMailError("NO_RECIPIENTS", "Cannot send without recipients (--to / --cc / --bcc).")
        nid = self._create_draft(subject, bh, to_l, cc_l, bcc_l, rt_l, importance)
        self.add_attachments(nid, attach, force=force)
        return self._finish_compose(nid, send=send, at=at, dry_run=dry_run)

    def respond(
        self,
        kind: str,
        ids: list[str],
        to: Optional[str],
        cc: Optional[str],
        bcc: Optional[str],
        subject: Optional[str],
        body: Optional[str],
        body_file: Optional[str],
        body_stdin: bool,
        as_html: bool,
        attach: Optional[list[str]],
        importance: Optional[str],
        no_signature: bool,
        send: bool,
        at: Optional[str],
        dry_run: bool,
        force: bool,
    ) -> dict:
        orig_id = self.refs.expand(ids)[0]
        bh = self.resolve_body_html(body, body_file, body_stdin, as_html, include_signature=not no_signature)
        if kind != "forward" and not bh:
            raise TumMailError("MISSING_BODY", f"{kind} requires --body, --body-file, or --body-stdin.")
        to_l = parse_recipients(to)
        cc_l = parse_recipients(cc)
        bcc_l = parse_recipients(bcc)
        if kind == "forward" and (send or at) and len(to_l) == 0:
            raise TumMailError("NO_RECIPIENTS", "forward requires --to before sending.")
        nid = self._create_response(kind, orig_id, bh)
        ups = ""
        if to_l:
            ups += self.append_field("message:ToRecipients", mailbox_xml("ToRecipients", to_l))
        if cc_l:
            ups += self.append_field("message:CcRecipients", mailbox_xml("CcRecipients", cc_l))
        if bcc_l:
            ups += self.append_field("message:BccRecipients", mailbox_xml("BccRecipients", bcc_l))
        if subject:
            ups += self.set_field("item:Subject", f"<t:Subject>{esc(subject)}</t:Subject>")
        if importance:
            ups += self.set_field("item:Importance", f"<t:Importance>{esc(importance)}</t:Importance>")
        if ups:
            self.update_one(nid, ups)
        self.add_attachments(nid, attach, force=force)
        return self._finish_compose(nid, send=send, at=at, dry_run=dry_run)

    def update_draft(
        self,
        ids: list[str],
        to: Optional[str],
        cc: Optional[str],
        bcc: Optional[str],
        subject: Optional[str],
        body: Optional[str],
        body_file: Optional[str],
        body_stdin: bool,
        as_html: bool,
        attach: Optional[list[str]],
        remove_attachment: Optional[list[str]],
        importance: Optional[str],
        no_signature: bool,
        send: bool,
        at: Optional[str],
        dry_run: bool,
        force: bool,
    ) -> dict:
        did = self.refs.expand(ids)[0]
        node = self.get_items([did], as_html=True)[0]
        if xml_text(node, "t:IsDraft") != "true":
            raise TumMailError("NOT_A_DRAFT", "Only drafts can be edited.")
        sa = xml_text(node, "t:ExtendedProperty/t:Value")
        if sa:
            raise TumMailError(
                "ALREADY_SCHEDULED",
                f"This draft is scheduled for {fmt_local_dt(sa)} and cannot be edited directly. Run unschedule first.",
            )

        ups = ""
        for val, field in ((to, "ToRecipients"), (cc, "CcRecipients"), (bcc, "BccRecipients")):
            if val is not None:
                lst = parse_recipients(val)
                if lst:
                    ups += self.set_field(f"message:{field}", mailbox_xml(field, lst))
                else:
                    ups += self.delete_field(f"message:{field}")
        if subject is not None:
            ups += self.set_field("item:Subject", f"<t:Subject>{esc(subject)}</t:Subject>")
        if importance is not None:
            ups += self.set_field("item:Importance", f"<t:Importance>{esc(importance)}</t:Importance>")

        bh = self.resolve_body_html(body, body_file, body_stdin, as_html, include_signature=not no_signature)
        note = None
        if bh is not None:
            old_html = xml_text(node, "t:Body")
            is_resp = bool(xml_text(node, "t:InReplyTo")) or (old_html is not None and "divRplyFwdMsg" in old_html)
            if is_resp and not force:
                tail = self.extract_quote_tail(old_html)
                if not tail:
                    raise TumMailError(
                        "QUOTE_NOT_FOUND",
                        "Could not locate the quoted thread in this reply/forward draft. Pass --force to replace the whole body.",
                    )
                bh = bh + tail
                note = "quoted thread preserved"
            ups += self.set_field("item:Body", f'<t:Body BodyType="HTML">{esc(bh)}</t:Body>')

        if ups:
            self.update_one(did, ups)
        self.add_attachments(did, attach, force=force)
        if remove_attachment:
            self.remove_attachments(did, remove_attachment)

        res = self._finish_compose(did, send=send, at=at, dry_run=dry_run)
        if note:
            res["note"] = note
        return res

    def scheduled(self) -> dict:
        restr = f"<t:Exists>{DEFER_TAG_XML}</t:Exists>"
        items: list[dict] = []
        for fd in ("outbox", "drafts"):
            doc = self.find_items([f'<t:DistinguishedFolderId Id="{fd}"/>'], None, 100, 0, restr)
            for n in xml_findall(doc, ".//m:RootFolder/t:Items/*"):
                s = self.item_summary(n)
                s["folder"] = fd
                items.append(s)
        items.sort(key=lambda x: x.get("sendAt") or "")
        return {"ok": True, "count": len(items), "timeZone": self.client.win_tz, "items": items}

    def unschedule(self, ids: list[str]) -> dict:
        sid = self.refs.expand(ids)[0]
        node = self.get_items([sid], as_html=True, prop_list=GET_PROPS + ["message:References"])[0]
        sa = xml_text(node, "t:ExtendedProperty/t:Value")
        if not sa:
            raise TumMailError("NOT_SCHEDULED", "This message is not scheduled (no deferred send time).")
        sa_local = parse_ews_dt(sa)
        if sa_local < datetime.now().astimezone() + timedelta(seconds=60):
            raise TumMailError(
                "TOO_LATE_TO_CANCEL",
                f"Too late to cancel safely: due at {sa_local.strftime('%H:%M:%S')}. Check Sent Items shortly.",
            )

        rcpts: dict[str, list[dict[str, str]]] = {}
        for tag in ("ToRecipients", "CcRecipients", "BccRecipients", "ReplyTo"):
            rcpts[tag] = [
                {"name": xml_text(mb, "t:Name") or "", "email": xml_text(mb, "t:EmailAddress") or ""}
                for mb in xml_findall(node, f"t:{tag}/t:Mailbox")
            ]

        parts = ["<t:Message>"]
        subj = xml_text(node, "t:Subject")
        if subj:
            parts.append(f"<t:Subject>{esc(subj)}</t:Subject>")
        bh = xml_text(node, "t:Body")
        if bh:
            parts.append(f'<t:Body BodyType="HTML">{esc(bh)}</t:Body>')
        imp = xml_text(node, "t:Importance")
        if imp:
            parts.append(f"<t:Importance>{esc(imp)}</t:Importance>")
        irt = xml_text(node, "t:InReplyTo")
        if irt:
            parts.append(f"<t:InReplyTo>{esc(irt)}</t:InReplyTo>")
        cats = [c.text for c in xml_findall(node, "t:Categories/t:String") if c.text]
        if cats:
            parts.append("<t:Categories>" + "".join(f"<t:String>{esc(c)}</t:String>" for c in cats) + "</t:Categories>")
        for tag in ("ToRecipients", "CcRecipients", "BccRecipients", "ReplyTo"):
            parts.append(mailbox_xml(tag, rcpts[tag]))
        refs = xml_text(node, "t:References")
        if refs:
            parts.append(f"<t:References>{esc(refs)}</t:References>")
        parts.append("</t:Message>")

        doc = self.client.invoke(
            '<m:CreateItem MessageDisposition="SaveOnly">'
            '<m:SavedItemFolderId><t:DistinguishedFolderId Id="drafts"/></m:SavedItemFolderId>'
            f"<m:Items>{''.join(parts)}</m:Items></m:CreateItem>"
        )
        nid = xml_attr(doc, ".//m:Items/*/t:ItemId", "Id")
        if not nid:
            raise TumMailError("UNSCHEDULE_FAILED", "Could not create replacement draft; scheduled message left untouched.")

        # Clone all attachments (FileAttachment and ItemAttachment)
        orig_atts = xml_findall(node, "t:Attachments/*")
        if orig_atts:
            att_xml_parts = []
            for a in orig_atts:
                aid = xml_attr(a, "t:AttachmentId", "Id") or ""
                kind = a.tag.split("}")[-1]
                g = self.client.invoke(
                    "<m:GetAttachment><m:AttachmentShape><t:IncludeMimeContent>true</t:IncludeMimeContent></m:AttachmentShape>"
                    f'<m:AttachmentIds><t:AttachmentId Id="{esc(aid)}"/></m:AttachmentIds></m:GetAttachment>'
                )
                if kind == "FileAttachment":
                    fa = xml_find(g, ".//t:FileAttachment")
                    if fa is None:
                        raise TumMailError("UNSCHEDULE_FAILED", "Failed to read file attachment while cloning draft; scheduled message left untouched.")
                    ax = f"<t:FileAttachment><t:Name>{esc(xml_text(fa, 't:Name'))}</t:Name>"
                    ct = xml_text(fa, "t:ContentType")
                    if ct:
                        ax += f"<t:ContentType>{esc(ct)}</t:ContentType>"
                    cid = xml_text(fa, "t:ContentId")
                    if cid:
                        ax += f"<t:ContentId>{esc(cid)}</t:ContentId>"
                    if xml_text(fa, "t:IsInline") == "true":
                        ax += "<t:IsInline>true</t:IsInline>"
                    ax += f"<t:Content>{xml_text(fa, 't:Content') or ''}</t:Content></t:FileAttachment>"
                    att_xml_parts.append(ax)
                else:
                    mime = xml_text(g, ".//t:ItemAttachment/*/t:MimeContent")
                    aname = xml_text(a, "t:Name") or "message.eml"
                    if not mime:
                        raise TumMailError("UNSCHEDULE_FAILED", f"Cannot clone embedded item attachment '{aname}'; scheduled message left untouched.")
                    if not aname.lower().endswith(".eml"):
                        aname += ".eml"
                    att_xml_parts.append(
                        f"<t:FileAttachment><t:Name>{esc(aname)}</t:Name><t:ContentType>message/rfc822</t:ContentType><t:Content>{mime}</t:Content></t:FileAttachment>"
                    )

            self.client.invoke(
                f'<m:CreateAttachment><m:ParentItemId Id="{esc(nid)}"/><m:Attachments>{"".join(att_xml_parts)}</m:Attachments></m:CreateAttachment>'
            )

        chk = self.item_detail(self.get_items([nid])[0], 50)
        expected_rcpts = sum(len(rcpts[t]) for t in ("ToRecipients", "CcRecipients", "BccRecipients"))
        if self.recipient_count(chk) != expected_rcpts or len(chk.get("attachments") or []) != len(orig_atts):
            raise TumMailError(
                "UNSCHEDULE_MISMATCH",
                f"Replacement draft {chk['ref']} failed verification; scheduled message left untouched.",
            )

        try:
            self.client.invoke(f'<m:DeleteItem DeleteType="HardDelete"><m:ItemIds>{self.item_ids_xml([sid])}</m:ItemIds></m:DeleteItem>')
        except Exception as exc:
            raise TumMailError(
                "CANCEL_INCOMPLETE",
                f"Replacement draft {chk['ref']} was created, but deleting the scheduled original FAILED ({exc}). "
                f"It WILL still send at {sa_local.strftime('%Y-%m-%d %H:%M')} unless deleted in OWA or via retry.",
            )

        new_node = self.get_items([nid])[0]
        return {
            "ok": True,
            "status": "unscheduled",
            "note": "Scheduled copy deleted; an identical unscheduled draft was created.",
            "draft": self.item_detail(new_node, 300),
        }

    def _move_items(self, ids: list[str], folder_xml: str) -> list[str]:
        doc = self.client.invoke(
            f'<m:MoveItem ReturnNewItemIds="true"><m:ToFolderId>{folder_xml}</m:ToFolderId><m:ItemIds>{self.item_ids_xml(ids)}</m:ItemIds></m:MoveItem>'
        )
        return [
            self.refs.get_ref(el.attrib["Id"])
            for el in xml_findall(doc, ".//m:MoveItemResponseMessage/m:Items/*/t:ItemId")
            if el.attrib.get("Id")
        ]

    def move(self, ids: list[str], folder: str) -> dict:
        fobj = self.resolve_folder(folder)
        resolved = self.refs.expand(ids)
        new_refs = self._move_items(resolved, fobj["xml"])
        out: dict = {"ok": True, "status": "moved", "count": len(resolved), "folder": fobj["name"], "refs": new_refs}
        if len(new_refs) < len(resolved):
            out["note"] = "Server did not return new ids for all moved items; list destination folder for fresh refs."
        return out

    def trash(self, ids: list[str]) -> dict:
        resolved = self.refs.expand(ids)
        new_refs = self._move_items(resolved, '<t:DistinguishedFolderId Id="deleteditems"/>')
        out: dict = {"ok": True, "status": "moved_to_deleted_items", "count": len(resolved), "refs": new_refs}
        if len(new_refs) < len(resolved):
            out["note"] = "Server did not return new ids for all trashed items; list trash for fresh refs."
        return out

    def untrash(self, ids: list[str], folder: Optional[str] = None) -> dict:
        fobj = self.resolve_folder(folder or "inbox")
        resolved = self.refs.expand(ids)
        new_refs = self._move_items(resolved, fobj["xml"])
        out: dict = {"ok": True, "status": "restored", "count": len(resolved), "folder": fobj["name"], "refs": new_refs}
        if len(new_refs) < len(resolved):
            out["note"] = "Server did not return new ids for all restored items; list destination folder for fresh refs."
        return out

    def purge(self, ids: list[str], force: bool = False) -> dict:
        if not force:
            raise TumMailError("CONFIRMATION_REQUIRED", "purge deletes permanently; it requires --force after explicit user confirmation.")
        resolved = self.refs.expand(ids)
        self.client.invoke(f'<m:DeleteItem DeleteType="SoftDelete"><m:ItemIds>{self.item_ids_xml(resolved)}</m:ItemIds></m:DeleteItem>')
        return {"ok": True, "status": "purged", "count": len(resolved)}

    def mark(
        self,
        ids: list[str],
        read: bool = False,
        unread: bool = False,
        flag: bool = False,
        unflag: bool = False,
        complete: bool = False,
        importance: Optional[str] = None,
    ) -> dict:
        resolved = self.refs.expand(ids)
        ups = ""
        if read:
            ups += self.set_field("message:IsRead", "<t:IsRead>true</t:IsRead>")
        elif unread:
            ups += self.set_field("message:IsRead", "<t:IsRead>false</t:IsRead>")
        if flag:
            ups += self.set_field("item:Flag", "<t:Flag><t:FlagStatus>Flagged</t:FlagStatus></t:Flag>")
        elif complete:
            ups += self.set_field(
                "item:Flag",
                f"<t:Flag><t:FlagStatus>Complete</t:FlagStatus><t:CompleteDate>{to_utc_iso(datetime.now())}</t:CompleteDate></t:Flag>",
            )
        elif unflag:
            ups += self.set_field("item:Flag", "<t:Flag><t:FlagStatus>NotFlagged</t:FlagStatus></t:Flag>")
        if importance:
            ups += self.set_field("item:Importance", f"<t:Importance>{esc(importance)}</t:Importance>")
        if not ups:
            raise TumMailError("MISSING_FLAGS", "mark requires --read/--unread, --flag/--unflag/--complete, and/or --importance.")
        changes = "".join(
            f"<t:ItemChange>{self.item_ids_xml([iid])}<t:Updates>{ups}</t:Updates></t:ItemChange>"
            for iid in resolved
        )
        self.client.invoke(
            f'<m:UpdateItem MessageDisposition="SaveOnly" ConflictResolution="AlwaysOverwrite" SuppressReadReceipts="true"><m:ItemChanges>{changes}</m:ItemChanges></m:UpdateItem>'
        )
        return {"ok": True, "status": "updated", "count": len(resolved)}

    def label(self, ids: list[str], add: Optional[list[str]] = None, remove: Optional[list[str]] = None) -> dict:
        resolved = self.refs.expand(ids)
        add_l = [x.strip() for item in (add or []) for x in item.split(",") if x.strip()]
        rem_l = [x.strip() for item in (remove or []) for x in item.split(",") if x.strip()]
        if not add_l and not rem_l:
            raise TumMailError("MISSING_LABELS", "label requires --add and/or --remove.")
        out_items = []
        for n in self.get_items(resolved, prop_list=["item:Categories"]):
            iid = xml_attr(n, "t:ItemId", "Id") or ""
            cur = [c.text for c in xml_findall(n, "t:Categories/t:String") if c.text]
            for a in add_l:
                if not any(c.lower() == a.lower() for c in cur):
                    cur.append(a)
            new_l = [c for c in cur if not any(r.lower() == c.lower() for r in rem_l)]
            if new_l:
                self.update_one(
                    iid,
                    self.set_field("item:Categories", "<t:Categories>" + "".join(f"<t:String>{esc(x)}</t:String>" for x in new_l) + "</t:Categories>"),
                )
            else:
                self.update_one(iid, self.delete_field("item:Categories"))
            out_items.append({"ref": self.refs.get_ref(iid), "labels": new_l})
        return {"ok": True, "status": "labeled", "items": out_items}

    def junk(self, ids: list[str], off: bool = False) -> dict:
        resolved = self.refs.expand(ids)
        is_j = "false" if off else "true"
        doc = self.client.invoke(f'<m:MarkAsJunk IsJunk="{is_j}" MoveItem="true"><m:ItemIds>{self.item_ids_xml(resolved)}</m:ItemIds></m:MarkAsJunk>')
        new_refs = [self.refs.get_ref(el.attrib["Id"]) for el in xml_findall(doc, ".//m:MovedItemId") if el.attrib.get("Id")]
        return {"ok": True, "status": "not_junk_moved_to_inbox" if off else "junk_moved_to_junk_folder", "refs": new_refs}

    def folder_create(self, name: str, parent: Optional[str] = None) -> dict:
        pf = self.resolve_folder(parent) if parent else {"xml": '<t:DistinguishedFolderId Id="msgfolderroot"/>', "name": "(top level)"}
        self.client.invoke(
            f"<m:CreateFolder><m:ParentFolderId>{pf['xml']}</m:ParentFolderId>"
            f"<m:Folders><t:Folder><t:FolderClass>IPF.Note</t:FolderClass><t:DisplayName>{esc(name)}</t:DisplayName></t:Folder></m:Folders></m:CreateFolder>"
        )
        self._folders_cache = None
        return {"ok": True, "status": "folder_created", "parent": pf["name"], "name": name}

    def folder_rename(self, folder: str, name: str) -> dict:
        fobj = self.resolve_folder(folder)
        if fobj.get("dn"):
            raise TumMailError("PROTECTED_FOLDER", "Refusing to rename a well-known folder.")
        self.client.invoke(
            f"<m:UpdateFolder><m:FolderChanges><t:FolderChange>{fobj['xml']}"
            f'<t:Updates><t:SetFolderField><t:FieldURI FieldURI="folder:DisplayName"/><t:Folder><t:DisplayName>{esc(name)}</t:DisplayName></t:Folder></t:SetFolderField></t:Updates>'
            "</t:FolderChange></m:FolderChanges></m:UpdateFolder>"
        )
        self._folders_cache = None
        return {"ok": True, "status": "folder_renamed", "from": fobj["name"], "to": name}

    def folder_delete(self, folder: str) -> dict:
        fobj = self.resolve_folder(folder)
        if fobj.get("dn"):
            raise TumMailError("PROTECTED_FOLDER", "Refusing to delete a well-known folder.")
        self.client.invoke(f'<m:DeleteFolder DeleteType="MoveToDeletedItems"><m:FolderIds>{fobj["xml"]}</m:FolderIds></m:DeleteFolder>')
        self._folders_cache = None
        return {"ok": True, "status": "folder_moved_to_deleted_items", "folder": fobj["name"]}


# --------------------------------------------------------------------- Doctor, Auth & Config

def build_service(ews_override: Optional[str] = None, domain_override: Optional[str] = None) -> MailService:
    cfg = load_config()
    ews_url = (ews_override or cfg.get("ews") or DEFAULT_EWS_URL).strip()
    domain = (domain_override or cfg.get("domain") or DEFAULT_DOMAIN).strip().upper()
    user, password, dom, _ = load_credentials(ews_url, domain)
    win_tz = get_windows_tz_id(cfg)
    client = EwsClient(ews_url=ews_url, user=user, password=password, domain=dom, win_tz=win_tz)
    return MailService(client=client, refs=RefStore(), cfg=cfg)


def action_doctor(ews_override: Optional[str] = None) -> dict:
    cfg = load_config()
    ews_url = (ews_override or cfg.get("ews") or DEFAULT_EWS_URL).strip()
    domain = (cfg.get("domain") or DEFAULT_DOMAIN).strip().upper()
    app_dir = get_app_dir()
    cache_dir = get_cache_dir()
    blk = read_auth_block()

    cred_status: dict = {"configured": False, "backend": None, "user": None}
    try:
        u, _, d, bname = load_credentials(ews_url, domain)
        cred_status = {"configured": True, "backend": bname, "user": u, "domain": d}
    except TumMailError as e:
        cred_status = {"configured": False, "error": e.code}

    # Safe unauthenticated probe (does NOT transmit credentials or trigger lockout)
    probe: dict = {"reachable": False, "ews": ews_url}
    try:
        parsed = urllib.parse.urlparse(ews_url)
        port = parsed.port or (443 if parsed.scheme == "https" else 80)
        if parsed.scheme == "https":
            conn: http.client.HTTPConnection = http.client.HTTPSConnection(parsed.hostname, port, timeout=8)
        else:
            conn = http.client.HTTPConnection(parsed.hostname, port, timeout=8)
        conn.request("HEAD", parsed.path or "/EWS/Exchange.asmx")
        r = conn.getresponse()
        r.read()
        www = r.getheader("WWW-Authenticate") or ""
        conn.close()
        probe = {
            "reachable": True,
            "ews": ews_url,
            "httpStatus": r.status,
            "ntlmAdvertised": "NTLM" in www or "Negotiate" in www,
        }
    except Exception as exc:
        probe = {"reachable": False, "ews": ews_url, "error": str(exc)}

    return {
        "ok": True,
        "version": VERSION,
        "os": platform.system(),
        "python": platform.python_version(),
        "appDir": str(app_dir),
        "cacheDir": str(cache_dir),
        "recommendedBackend": choose_backend("auto"),
        "timeZone": get_windows_tz_id(cfg),
        "ianaTimeZone": detect_iana_timezone(),
        "credentials": cred_status,
        "authBlocked": bool(blk),
        "authBlockInfo": blk,
        "serverProbe": probe,
    }


def action_auth(
    sub: str,
    user: Optional[str] = None,
    password_stdin: bool = False,
    backend: str = "auto",
    no_verify: bool = False,
    force: bool = False,
    ews_override: Optional[str] = None,
    domain_override: Optional[str] = None,
) -> dict:
    cfg = load_config()
    ews_url = (ews_override or cfg.get("ews") or DEFAULT_EWS_URL).strip()
    domain = (domain_override or cfg.get("domain") or DEFAULT_DOMAIN).strip().upper()
    s = (sub or "status").lower()

    if s == "status":
        blk = read_auth_block()
        try:
            u, pw, d, bname = load_credentials(ews_url, domain)
            fp = credential_fingerprint(ews_url, d, u, pw)
            is_blocked = bool(blk and blk.get("blocked_fingerprint") == fp)
            return {
                "ok": True,
                "configured": True,
                "user": u,
                "domain": d,
                "backend": bname,
                "server": ews_url,
                "blocked": is_blocked,
                "authBlockInfo": blk if is_blocked else None,
            }
        except TumMailError as e:
            return {"ok": True, "configured": False, "server": ews_url, "reason": e.code, "authBlockInfo": blk}

    if s == "clear":
        res = clear_credentials(ews_url)
        return {"ok": True, "status": "cleared", **res}

    if s == "setup":
        raw_u = (user or "").strip()
        if not raw_u:
            if not sys.stdin.isatty():
                raise TumMailError("MISSING_USER", "Pass --user <TUM-ID> when running non-interactively.")
            raw_u = input("TUM-ID (e.g. ab12xyz, not full email): ").strip()
        if password_stdin:
            pw = sys.stdin.read().rstrip("\r\n")
        else:
            if not sys.stdin.isatty():
                raise TumMailError("MISSING_PASSWORD", "Use --password-stdin or run in an interactive terminal.")
            pw = getpass.getpass(f"TUM password for {raw_u}: ")

        if not raw_u or not pw:
            raise TumMailError("MISSING_CREDENTIAL", "Both username (TUM-ID) and password must be non-empty.")

        norm_u, norm_d = normalize_username(raw_u, domain)
        fp = credential_fingerprint(ews_url, norm_d, norm_u, pw)
        blk = read_auth_block()
        if blk and blk.get("blocked_fingerprint") == fp and not force:
            raise TumMailError(
                "SAME_BLOCKED_PASSWORD",
                "This exact password was previously rejected (HTTP 401). Refusing to overwrite/retry to avoid an LRZ lockout. "
                "Enter your new password, or pass --force if your account password was reset to this value.",
            )

        stored_in = save_credentials(ews_url, norm_u, pw, backend=backend)
        if blk and blk.get("blocked_fingerprint") != fp:
            clear_auth_block()
        elif force:
            clear_auth_block()

        verified = None
        profile = None
        if not no_verify:
            svc = MailService(
                client=EwsClient(ews_url=ews_url, user=norm_u, password=pw, domain=norm_d, win_tz=get_windows_tz_id(cfg)),
                refs=RefStore(),
                cfg=load_config(),
            )
            try:
                info = svc.whoami()
                verified = True
                profile = {"name": info.get("name"), "email": info.get("email")}
            finally:
                svc.client.close()

        return {
            "ok": True,
            "status": "saved",
            "user": norm_u,
            "domain": norm_d,
            "backend": stored_in,
            "server": ews_url,
            "verified": verified,
            "profile": profile,
        }

    raise TumMailError("UNKNOWN_AUTH_ACTION", f"Unknown auth subcommand '{sub}'. Use: setup, status, clear.")


def action_config(sub: str, key: Optional[str] = None, value: Optional[str] = None) -> dict:
    s = (sub or "get").lower()
    cfg = load_config()
    allowed = {"ews", "domain", "display_name", "signature", "download_dir", "timezone", "backend"}
    if s == "get":
        return {"ok": True, "path": str(get_app_dir() / "config.json"), "config": cfg}
    if s == "set":
        if not key or key not in allowed:
            raise TumMailError("INVALID_CONFIG_KEY", f"Config key must be one of: {', '.join(sorted(allowed))}")
        if value is None or value == "-":
            cfg.pop(key, None)
        else:
            cfg[key] = value
        save_config(cfg)
        return {"ok": True, "status": "updated", "config": cfg}
    if s == "reset":
        save_config({})
        return {"ok": True, "status": "reset", "config": {}}
    raise TumMailError("UNKNOWN_CONFIG_ACTION", f"Unknown config subcommand '{sub}'. Use: get, set, reset.")


# --------------------------------------------------------------------- MCP Server (Stdio JSON-RPC 2.0)

MCP_TOOLS = [
    {
        "name": "tum_mail_status",
        "description": "Check TUM Mail local setup, credential status, and server reachability (doctor) or verify mailbox identity and folder counts (whoami).",
        "inputSchema": {
            "type": "object",
            "properties": {
                "mode": {"type": "string", "enum": ["doctor", "whoami"], "default": "whoami"},
            },
        },
        "annotations": {"readOnlyHint": True, "destructiveHint": False, "idempotentHint": True, "openWorldHint": True},
    },
    {
        "name": "tum_mail_triage",
        "description": "Summarize unread inbox messages, flagged messages, and scheduled outgoing drafts in a single call.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "max": {"type": "integer", "minimum": 1, "maximum": 100, "default": 30},
                "days": {"type": "integer", "minimum": 1, "maximum": 90, "default": 7},
            },
        },
        "annotations": {"readOnlyHint": True, "destructiveHint": False, "idempotentHint": True, "openWorldHint": True},
    },
    {
        "name": "tum_mail_list",
        "description": "List or search messages in a TUM Exchange folder (or 'all' folders) using optional AQS query, unread/flagged/attachment filters, and date bounds.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "folder": {"type": "string", "default": "inbox", "description": "inbox, sent, drafts, junk, trash, outbox, folder path, or 'all'"},
                "query": {"type": "string", "description": "Exchange AQS query, e.g. 'from:prof subject:thesis'"},
                "unread": {"type": "boolean", "default": False},
                "flagged": {"type": "boolean", "default": False},
                "has_attachments": {"type": "boolean", "default": False},
                "since": {"type": "string", "description": "YYYY-MM-DD or YYYY-MM-DD HH:MM"},
                "before": {"type": "string", "description": "YYYY-MM-DD or YYYY-MM-DD HH:MM"},
                "max": {"type": "integer", "minimum": 1, "maximum": 200, "default": 20},
                "offset": {"type": "integer", "minimum": 0, "default": 0},
            },
        },
        "annotations": {"readOnlyHint": True, "destructiveHint": False, "idempotentHint": True, "openWorldHint": True},
    },
    {
        "name": "tum_mail_get",
        "description": "Read one or more messages by short ref, or fetch the entire email conversation thread (thread=true). Does not mark messages as read.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "ids": {"type": "array", "items": {"type": "string"}, "minItems": 1},
                "thread": {"type": "boolean", "default": False},
                "unique": {"type": "boolean", "default": False},
                "html": {"type": "boolean", "default": False},
                "max_chars": {"type": "integer", "default": 20000},
                "max": {"type": "integer", "default": 20},
            },
            "required": ["ids"],
        },
        "annotations": {"readOnlyHint": True, "destructiveHint": False, "idempotentHint": True, "openWorldHint": True},
    },
    {
        "name": "tum_mail_folders",
        "description": "List all mail folders with unread and total counts.",
        "inputSchema": {
            "type": "object",
            "properties": {"full": {"type": "boolean", "default": False}},
        },
        "annotations": {"readOnlyHint": True, "destructiveHint": False, "idempotentHint": True, "openWorldHint": True},
    },
    {
        "name": "tum_mail_resolve",
        "description": "Look up a person or email address in the TUM / MWN Exchange Active Directory.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "name": {"type": "string"},
                "max": {"type": "integer", "minimum": 1, "maximum": 50, "default": 20},
            },
            "required": ["name"],
        },
        "annotations": {"readOnlyHint": True, "destructiveHint": False, "idempotentHint": True, "openWorldHint": True},
    },
    {
        "name": "tum_mail_scheduled",
        "description": "List drafts currently queued on the Exchange server for deferred sending.",
        "inputSchema": {"type": "object", "properties": {}},
        "annotations": {"readOnlyHint": True, "destructiveHint": False, "idempotentHint": True, "openWorldHint": True},
    },
    {
        "name": "tum_mail_download",
        "description": "Download attachments from a message or export a message as an .eml file to a local directory.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "id": {"type": "string"},
                "export_eml": {"type": "boolean", "default": False},
                "indices": {"type": "array", "items": {"type": "integer"}},
                "name_pattern": {"type": "string"},
                "out_dir": {"type": "string"},
                "full": {"type": "boolean", "default": False},
            },
            "required": ["id"],
        },
        "annotations": {"readOnlyHint": False, "destructiveHint": False, "idempotentHint": False, "openWorldHint": True},
    },
    {
        "name": "tum_mail_compose",
        "description": "Create a new draft, reply, reply-all, or forward draft saved in Drafts. Never sends directly; always use tum_mail_send after user approval.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "mode": {"type": "string", "enum": ["draft", "reply", "replyall", "forward"], "default": "draft"},
                "id": {"type": "string", "description": "Original message ref (required for reply/replyall/forward)"},
                "to": {"type": "string"},
                "cc": {"type": "string"},
                "bcc": {"type": "string"},
                "reply_to": {"type": "string"},
                "subject": {"type": "string"},
                "body": {"type": "string"},
                "html": {"type": "boolean", "default": False},
                "attach": {"type": "array", "items": {"type": "string"}},
                "importance": {"type": "string", "enum": ["Low", "Normal", "High"]},
                "no_signature": {"type": "boolean", "default": False},
            },
        },
        "annotations": {"readOnlyHint": False, "destructiveHint": False, "idempotentHint": False, "openWorldHint": True},
    },
    {
        "name": "tum_mail_update_draft",
        "description": "Edit an existing unscheduled draft (recipients, subject, body, attachments). Preserves quoted threads on reply/forward drafts unless force=true.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "id": {"type": "string"},
                "to": {"type": "string"},
                "cc": {"type": "string"},
                "bcc": {"type": "string"},
                "subject": {"type": "string"},
                "body": {"type": "string"},
                "html": {"type": "boolean", "default": False},
                "attach": {"type": "array", "items": {"type": "string"}},
                "remove_attachment": {"type": "array", "items": {"type": "string"}},
                "importance": {"type": "string", "enum": ["Low", "Normal", "High"]},
                "force": {"type": "boolean", "default": False},
            },
            "required": ["id"],
        },
        "annotations": {"readOnlyHint": False, "destructiveHint": False, "idempotentHint": True, "openWorldHint": True},
    },
    {
        "name": "tum_mail_unschedule",
        "description": "Cancel a scheduled deferred send and convert it back into an editable normal draft.",
        "inputSchema": {
            "type": "object",
            "properties": {"id": {"type": "string"}},
            "required": ["id"],
        },
        "annotations": {"readOnlyHint": False, "destructiveHint": False, "idempotentHint": False, "openWorldHint": True},
    },
    {
        "name": "tum_mail_organize",
        "description": "Mark read/unread/flagged/complete, add/remove category labels, move to a folder, trash, untrash, or mark/unmark junk.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "action": {"type": "string", "enum": ["mark", "label", "move", "trash", "untrash", "junk", "labels"]},
                "ids": {"type": "array", "items": {"type": "string"}},
                "folder": {"type": "string"},
                "read": {"type": "boolean", "default": False},
                "unread": {"type": "boolean", "default": False},
                "flag": {"type": "boolean", "default": False},
                "unflag": {"type": "boolean", "default": False},
                "complete": {"type": "boolean", "default": False},
                "importance": {"type": "string", "enum": ["Low", "Normal", "High"]},
                "add": {"type": "array", "items": {"type": "string"}},
                "remove": {"type": "array", "items": {"type": "string"}},
                "off": {"type": "boolean", "default": False},
            },
            "required": ["action"],
        },
        "annotations": {"readOnlyHint": False, "destructiveHint": False, "idempotentHint": False, "openWorldHint": True},
    },
    {
        "name": "tum_mail_manage_folder",
        "description": "Create, rename, or move a custom mail folder to Deleted Items.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "action": {"type": "string", "enum": ["create", "rename", "delete"]},
                "folder": {"type": "string"},
                "name": {"type": "string"},
                "parent": {"type": "string"},
            },
            "required": ["action"],
        },
        "annotations": {"readOnlyHint": False, "destructiveHint": True, "idempotentHint": False, "openWorldHint": True},
    },
    {
        "name": "tum_mail_send",
        "description": "Preview (dry_run=true), immediately send, or server-side schedule (at='YYYY-MM-DD HH:MM' or '+2h') an existing draft. Always preview and confirm with the user before sending.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "id": {"type": "string"},
                "at": {"type": "string"},
                "dry_run": {"type": "boolean", "default": False},
            },
            "required": ["id"],
        },
        "annotations": {"readOnlyHint": False, "destructiveHint": True, "idempotentHint": False, "openWorldHint": True},
    },
    {
        "name": "tum_mail_purge",
        "description": "Permanently delete messages (SoftDelete). Requires confirm=true after explicit user approval.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "ids": {"type": "array", "items": {"type": "string"}, "minItems": 1},
                "confirm": {"type": "boolean", "default": False},
            },
            "required": ["ids", "confirm"],
        },
        "annotations": {"readOnlyHint": False, "destructiveHint": True, "idempotentHint": False, "openWorldHint": True},
    },
]


def _dispatch_mcp_tool(name: str, args: dict) -> dict:
    if name == "tum_mail_status":
        mode = (args.get("mode") or "whoami").lower()
        if mode == "doctor":
            return action_doctor()
        svc = build_service()
        try:
            return svc.whoami()
        finally:
            svc.client.close()

    svc = build_service()
    try:
        if name == "tum_mail_triage":
            return svc.triage(max_items=int(args.get("max", 30)), days=int(args.get("days", 7)))
        if name == "tum_mail_list":
            return svc.list_messages(
                folder=args.get("folder"),
                query=args.get("query"),
                unread=bool(args.get("unread", False)),
                flagged=bool(args.get("flagged", False)),
                has_attachments=bool(args.get("has_attachments", False)),
                since=args.get("since"),
                before=args.get("before"),
                max_items=int(args.get("max", 20)),
                offset=int(args.get("offset", 0)),
            )
        if name == "tum_mail_get":
            ids = list(args.get("ids") or [])
            if args.get("thread"):
                return svc.thread(ids, max_items=int(args.get("max", 20)), max_chars=int(args.get("max_chars", 3000)))
            return svc.get_messages(
                ids,
                as_html=bool(args.get("html", False)),
                unique=bool(args.get("unique", False)),
                max_chars=int(args.get("max_chars", 20000)),
            )
        if name == "tum_mail_folders":
            return svc.folders(full=bool(args.get("full", False)))
        if name == "tum_mail_resolve":
            return svc.resolve(name=str(args["name"]), max_items=int(args.get("max", 20)))
        if name == "tum_mail_scheduled":
            return svc.scheduled()
        if name == "tum_mail_download":
            if args.get("export_eml"):
                return svc.export_eml([str(args["id"])], out_dir=args.get("out_dir"))
            return svc.download(
                [str(args["id"])],
                indices=args.get("indices"),
                name_pattern=args.get("name_pattern"),
                out_dir=args.get("out_dir"),
                full=bool(args.get("full", False)),
            )
        if name == "tum_mail_compose":
            mode = (args.get("mode") or "draft").lower()
            if mode == "draft":
                return svc.draft(
                    to=args.get("to"),
                    cc=args.get("cc"),
                    bcc=args.get("bcc"),
                    reply_to=args.get("reply_to"),
                    subject=args.get("subject"),
                    body=args.get("body"),
                    body_file=None,
                    body_stdin=False,
                    as_html=bool(args.get("html", False)),
                    attach=args.get("attach"),
                    importance=args.get("importance"),
                    no_signature=bool(args.get("no_signature", False)),
                    send=False,
                    at=None,
                    dry_run=False,
                    force=False,
                )
            return svc.respond(
                kind=mode,
                ids=[str(args["id"])],
                to=args.get("to"),
                cc=args.get("cc"),
                bcc=args.get("bcc"),
                subject=args.get("subject"),
                body=args.get("body"),
                body_file=None,
                body_stdin=False,
                as_html=bool(args.get("html", False)),
                attach=args.get("attach"),
                importance=args.get("importance"),
                no_signature=bool(args.get("no_signature", False)),
                send=False,
                at=None,
                dry_run=False,
                force=False,
            )
        if name == "tum_mail_update_draft":
            return svc.update_draft(
                ids=[str(args["id"])],
                to=args.get("to"),
                cc=args.get("cc"),
                bcc=args.get("bcc"),
                subject=args.get("subject"),
                body=args.get("body"),
                body_file=None,
                body_stdin=False,
                as_html=bool(args.get("html", False)),
                attach=args.get("attach"),
                remove_attachment=args.get("remove_attachment"),
                importance=args.get("importance"),
                no_signature=False,
                send=False,
                at=None,
                dry_run=False,
                force=bool(args.get("force", False)),
            )
        if name == "tum_mail_unschedule":
            return svc.unschedule([str(args["id"])])
        if name == "tum_mail_organize":
            act = str(args["action"]).lower()
            if act == "labels":
                return svc.labels()
            ids = list(args.get("ids") or [])
            if act == "mark":
                return svc.mark(
                    ids,
                    read=bool(args.get("read", False)),
                    unread=bool(args.get("unread", False)),
                    flag=bool(args.get("flag", False)),
                    unflag=bool(args.get("unflag", False)),
                    complete=bool(args.get("complete", False)),
                    importance=args.get("importance"),
                )
            if act == "label":
                return svc.label(ids, add=args.get("add"), remove=args.get("remove"))
            if act == "move":
                return svc.move(ids, folder=str(args.get("folder") or ""))
            if act == "trash":
                return svc.trash(ids)
            if act == "untrash":
                return svc.untrash(ids, folder=args.get("folder"))
            if act == "junk":
                return svc.junk(ids, off=bool(args.get("off", False)))
            raise TumMailError("UNKNOWN_ACTION", f"Unsupported organize action '{act}'.")
        if name == "tum_mail_manage_folder":
            act = str(args["action"]).lower()
            if act == "create":
                return svc.folder_create(name=str(args["name"]), parent=args.get("parent"))
            if act == "rename":
                return svc.folder_rename(folder=str(args["folder"]), name=str(args["name"]))
            if act == "delete":
                return svc.folder_delete(folder=str(args["folder"]))
            raise TumMailError("UNKNOWN_ACTION", f"Unsupported folder action '{act}'.")
        if name == "tum_mail_send":
            did = svc.refs.expand([str(args["id"])])[0]
            return svc.send_draft(did, at=args.get("at"), dry_run=bool(args.get("dry_run", False)))
        if name == "tum_mail_purge":
            return svc.purge(list(args.get("ids") or []), force=bool(args.get("confirm", False)))
        raise TumMailError("UNKNOWN_TOOL", f"Unknown MCP tool '{name}'.")
    finally:
        svc.client.close()


def run_mcp_server() -> int:
    """Run JSON-RPC 2.0 MCP server over newline-delimited stdio."""
    while True:
        raw_line = sys.stdin.buffer.readline()
        if not raw_line:
            break
        line = raw_line.decode("utf-8", errors="replace").strip()
        if not line:
            continue
        req_id = None
        try:
            msg = json.loads(line)
            req_id = msg.get("id")
            method = msg.get("method")
            params = msg.get("params") or {}

            if method == "initialize":
                latest_proto = "2025-11-25"
                client_ver = params.get("protocolVersion") or latest_proto
                supported = {"2024-11-05", "2025-03-26", "2025-06-18", "2025-11-25"}
                proto = client_ver if client_ver in supported else latest_proto
                resp = {
                    "jsonrpc": "2.0",
                    "id": req_id,
                    "result": {
                        "protocolVersion": proto,
                        "capabilities": {"tools": {"listChanged": False}},
                        "serverInfo": {"name": "tum-mail", "version": VERSION},
                    },
                }
            elif method == "notifications/initialized":
                continue
            elif method == "ping":
                resp = {"jsonrpc": "2.0", "id": req_id, "result": {}}
            elif method == "tools/list":
                resp = {"jsonrpc": "2.0", "id": req_id, "result": {"tools": MCP_TOOLS}}
            elif method == "tools/call":
                tool_name = params.get("name", "")
                tool_args = params.get("arguments") or {}
                try:
                    result = _dispatch_mcp_tool(tool_name, tool_args)
                    is_err = not bool(result.get("ok", True))
                except TumMailError as e:
                    result = {"ok": False, "code": e.code, "error": str(e)}
                    is_err = True
                except Exception as exc:
                    result = {"ok": False, "code": "INTERNAL_ERROR", "error": str(exc)}
                    is_err = True
                resp = {
                    "jsonrpc": "2.0",
                    "id": req_id,
                    "result": {
                        "content": [{"type": "text", "text": json.dumps(result, ensure_ascii=False)}],
                        "isError": is_err,
                    },
                }
            else:
                if req_id is None:
                    continue
                resp = {
                    "jsonrpc": "2.0",
                    "id": req_id,
                    "error": {"code": -32601, "message": f"Method not found: {method}"},
                }
        except Exception as exc:
            if req_id is None:
                continue
            resp = {
                "jsonrpc": "2.0",
                "id": req_id,
                "error": {"code": -32700, "message": str(exc)},
            }

        out_bytes = (json.dumps(resp, ensure_ascii=False) + "\n").encode("utf-8")
        sys.stdout.buffer.write(out_bytes)
        sys.stdout.buffer.flush()
    return 0


# --------------------------------------------------------------------- CLI

def _help_payload() -> dict:
    return {
        "ok": True,
        "version": VERSION,
        "usage": "tummail <action> [options]  (or: python3 tummail.py <action> [options])",
        "setup": [
            "doctor                                   check environment, keyring backend, and server reachability",
            "auth setup|status|clear                  manage TUM-ID credentials in OS keyring",
            "config get|set|reset [key] [value]       view or edit persistent defaults (signature, download_dir, etc.)",
        ],
        "read": [
            "whoami                                   verify identity and print folder counts",
            "folders [--full]                         list folder tree and unread counts",
            "triage [--max 30] [--days 7]             unread inbox + flagged + scheduled summary",
            "list [--folder inbox|sent|drafts|junk|trash|outbox|<path>|all] [--query AQS] [--unread] [--flagged] [--has-attachments] [--since t] [--before t] [--max 20] [--offset 0]",
            "get --id ref[,ref] [--html] [--unique] [--max-chars 20000] [--full]",
            "thread --id ref [--max 20] [--max-chars 3000]",
            "download --id ref [--index 1 2] [--name '*.pdf'] [--out-dir dir] [--full]",
            "export --id ref[,ref] [--out-dir dir]    export message(s) as .eml",
            "resolve --name 'Surname' [--max 20]      TUM directory lookup",
            "labels                                   list Exchange category labels",
            "scheduled                                list server-side deferred sends",
        ],
        "write": [
            "draft --to a@tum.de [--cc ..] [--bcc ..] [--reply-to ..] --subject s (--body txt | --body-file f | --body-stdin) [--html] [--attach f1 f2] [--importance High] [--no-signature] [--send | --at t] [--dry-run]",
            "reply | replyall | forward --id ref (--body | --body-file | --body-stdin) [--to ..] [--cc ..] [--attach ..] [--send | --at t] [--dry-run]",
            "update --id draftref [--to|-cc|-bcc 'a@tum.de' or '-'] [--subject ..] [--body ..] [--attach ..] [--remove-attachment '*.pdf'] [--force]",
            "send --id draftref [--at '2026-12-01 08:30' | --at '+2h'] [--dry-run]",
            "unschedule --id ref                      cancel scheduled send back into Drafts",
        ],
        "organize": [
            "mark --id refs (--read|--unread) (--flag|--unflag|--complete) [--importance High]",
            "label --id refs [--add A B] [--remove C]",
            "move --id refs --folder <dest> ; trash --id refs ; untrash --id refs [--folder inbox] ; junk --id refs [--off]",
            "purge --id refs --force",
            "folder-create --name X [--parent path] ; folder-rename --folder path --name Y ; folder-delete --folder path",
        ],
        "mcp": [
            "mcp                                      run stdio JSON-RPC 2.0 MCP server",
        ],
    }


def _normalize_argv(argv: list[str]) -> list[str]:
    """Allow both POSIX --kebab-case and legacy PowerShell -PascalCase flags."""
    mapping = {
        "-id": "--id",
        "-folder": "--folder",
        "-query": "--query",
        "-max": "--max",
        "-offset": "--offset",
        "-unread": "--unread",
        "-read": "--read",
        "-flagged": "--flagged",
        "-hasattachments": "--has-attachments",
        "-since": "--since",
        "-before": "--before",
        "-to": "--to",
        "-cc": "--cc",
        "-bcc": "--bcc",
        "-replyto": "--reply-to",
        "-subject": "--subject",
        "-body": "--body",
        "-bodyfile": "--body-file",
        "-bodystdin": "--body-stdin",
        "-html": "--html",
        "-attach": "--attach",
        "-removeattachment": "--remove-attachment",
        "-importance": "--importance",
        "-send": "--send",
        "-at": "--at",
        "-dryrun": "--dry-run",
        "-name": "--name",
        "-parent": "--parent",
        "-index": "--index",
        "-outdir": "--out-dir",
        "-add": "--add",
        "-remove": "--remove",
        "-flag": "--flag",
        "-unflag": "--unflag",
        "-complete": "--complete",
        "-unique": "--unique",
        "-full": "--full",
        "-maxchars": "--max-chars",
        "-off": "--off",
        "-force": "--force",
        "-out": "--out",
        "-domain": "--domain",
        "-ews": "--ews",
    }
    out: list[str] = []
    for tok in argv:
        low = tok.lower()
        if low in mapping:
            out.append(mapping[low])
        else:
            out.append(tok)
    return out


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="tummail", add_help=False)
    p.add_argument("action", nargs="?", default="help")
    p.add_argument("subaction", nargs="?", default=None)
    p.add_argument("extra", nargs="*", default=[])
    p.add_argument("--id", action="append", dest="id")
    p.add_argument("--folder")
    p.add_argument("--query")
    p.add_argument("--max", type=int, default=20)
    p.add_argument("--offset", type=int, default=0)
    p.add_argument("--days", type=int, default=7)
    p.add_argument("--unread", action="store_true")
    p.add_argument("--read", action="store_true")
    p.add_argument("--flagged", action="store_true")
    p.add_argument("--has-attachments", action="store_true")
    p.add_argument("--since")
    p.add_argument("--before")
    p.add_argument("--to")
    p.add_argument("--cc")
    p.add_argument("--bcc")
    p.add_argument("--reply-to")
    p.add_argument("--subject")
    p.add_argument("--body")
    p.add_argument("--body-file")
    p.add_argument("--body-stdin", action="store_true")
    p.add_argument("--html", action="store_true")
    p.add_argument("--attach", nargs="+")
    p.add_argument("--remove-attachment", nargs="+")
    p.add_argument("--importance", choices=["Low", "Normal", "High"])
    p.add_argument("--no-signature", action="store_true")
    p.add_argument("--send", action="store_true")
    p.add_argument("--at")
    p.add_argument("--dry-run", action="store_true")
    p.add_argument("--name")
    p.add_argument("--parent")
    p.add_argument("--index", type=int, nargs="+")
    p.add_argument("--out-dir")
    p.add_argument("--add", nargs="+")
    p.add_argument("--remove", nargs="+")
    p.add_argument("--flag", action="store_true")
    p.add_argument("--unflag", action="store_true")
    p.add_argument("--complete", action="store_true")
    p.add_argument("--unique", action="store_true")
    p.add_argument("--full", action="store_true")
    p.add_argument("--max-chars", type=int, default=0)
    p.add_argument("--off", action="store_true")
    p.add_argument("--force", action="store_true")
    p.add_argument("--out")
    p.add_argument("--ews")
    p.add_argument("--domain")
    p.add_argument("--user")
    p.add_argument("--password-stdin", action="store_true")
    p.add_argument("--backend", default="auto", choices=["auto", "credman", "keychain", "secret-tool", "file"])
    p.add_argument("--no-verify", action="store_true")
    p.add_argument("-h", "--help", action="store_true", dest="help_flag")
    return p


def _emit(payload: dict, out_path: Optional[str] = None) -> None:
    text = json.dumps(payload, ensure_ascii=False, separators=(",", ":"))
    if out_path:
        _atomic_write_text(Path(out_path), text + "\n", mode=0o600)
    sys.stdout.write(text + "\n")
    sys.stdout.flush()


def main(argv: Optional[list[str]] = None) -> int:
    _force_utf8_stdio()
    raw_argv = list(sys.argv[1:] if argv is None else argv)
    ns = build_parser().parse_args(_normalize_argv(raw_argv))
    act = (ns.action or "help").lower()

    if ns.help_flag or act in ("help", "?", "-h", "--help"):
        _emit(_help_payload(), ns.out)
        return 0

    if act == "mcp":
        return run_mcp_server()

    try:
        if act == "doctor":
            _emit(action_doctor(ews_override=ns.ews), ns.out)
            return 0

        if act == "auth":
            res = action_auth(
                sub=ns.subaction or "status",
                user=ns.user,
                password_stdin=ns.password_stdin,
                backend=ns.backend,
                no_verify=ns.no_verify,
                force=ns.force,
                ews_override=ns.ews,
                domain_override=ns.domain,
            )
            _emit(res, ns.out)
            return 0

        if act == "config":
            key = ns.extra[0] if len(ns.extra) >= 1 else None
            val = ns.extra[1] if len(ns.extra) >= 2 else None
            _emit(action_config(ns.subaction or "get", key=key, value=val), ns.out)
            return 0

        svc = build_service(ews_override=ns.ews, domain_override=ns.domain)
        try:
            if act == "whoami":
                res = svc.whoami()
            elif act == "folders":
                res = svc.folders(full=ns.full)
            elif act == "triage":
                res = svc.triage(max_items=ns.max, days=ns.days)
            elif act in ("list", "search", "ls"):
                res = svc.list_messages(
                    folder=ns.folder,
                    query=ns.query,
                    unread=ns.unread,
                    flagged=ns.flagged,
                    has_attachments=ns.has_attachments,
                    since=ns.since,
                    before=ns.before,
                    max_items=ns.max,
                    offset=ns.offset,
                )
            elif act in ("get", "read", "show"):
                res = svc.get_messages(ns.id or [], as_html=ns.html, unique=ns.unique, max_chars=ns.max_chars, full=ns.full)
            elif act in ("thread", "conversation"):
                res = svc.thread(ns.id or [], max_items=ns.max, max_chars=ns.max_chars)
            elif act in ("download", "attachments", "save"):
                res = svc.download(ns.id or [], indices=ns.index, name_pattern=ns.name, out_dir=ns.out_dir, full=ns.full)
            elif act == "export":
                res = svc.export_eml(ns.id or [], out_dir=ns.out_dir)
            elif act in ("resolve", "lookup", "who"):
                if not ns.name:
                    raise TumMailError("MISSING_NAME", "resolve requires --name")
                res = svc.resolve(ns.name, max_items=ns.max)
            elif act in ("labels", "categories"):
                res = svc.labels()
            elif act in ("draft", "compose", "new"):
                res = svc.draft(
                    to=ns.to,
                    cc=ns.cc,
                    bcc=ns.bcc,
                    reply_to=ns.reply_to,
                    subject=ns.subject,
                    body=ns.body,
                    body_file=ns.body_file,
                    body_stdin=ns.body_stdin,
                    as_html=ns.html,
                    attach=ns.attach,
                    importance=ns.importance,
                    no_signature=ns.no_signature,
                    send=ns.send,
                    at=ns.at,
                    dry_run=ns.dry_run,
                    force=ns.force,
                )
            elif act in ("reply", "replyall", "reply-all", "forward", "fwd"):
                kind = "replyall" if act in ("replyall", "reply-all") else ("reply" if act == "reply" else "forward")
                res = svc.respond(
                    kind=kind,
                    ids=ns.id or [],
                    to=ns.to,
                    cc=ns.cc,
                    bcc=ns.bcc,
                    subject=ns.subject,
                    body=ns.body,
                    body_file=ns.body_file,
                    body_stdin=ns.body_stdin,
                    as_html=ns.html,
                    attach=ns.attach,
                    importance=ns.importance,
                    no_signature=ns.no_signature,
                    send=ns.send,
                    at=ns.at,
                    dry_run=ns.dry_run,
                    force=ns.force,
                )
            elif act in ("update", "edit"):
                res = svc.update_draft(
                    ids=ns.id or [],
                    to=ns.to,
                    cc=ns.cc,
                    bcc=ns.bcc,
                    subject=ns.subject,
                    body=ns.body,
                    body_file=ns.body_file,
                    body_stdin=ns.body_stdin,
                    as_html=ns.html,
                    attach=ns.attach,
                    remove_attachment=ns.remove_attachment,
                    importance=ns.importance,
                    no_signature=ns.no_signature,
                    send=ns.send,
                    at=ns.at,
                    dry_run=ns.dry_run,
                    force=ns.force,
                )
            elif act == "send":
                if ns.id:
                    did = svc.refs.expand(ns.id)[0]
                    res = svc.send_draft(did, at=ns.at, dry_run=ns.dry_run)
                else:
                    res = svc.draft(
                        to=ns.to,
                        cc=ns.cc,
                        bcc=ns.bcc,
                        reply_to=ns.reply_to,
                        subject=ns.subject,
                        body=ns.body,
                        body_file=ns.body_file,
                        body_stdin=ns.body_stdin,
                        as_html=ns.html,
                        attach=ns.attach,
                        importance=ns.importance,
                        no_signature=ns.no_signature,
                        send=True,
                        at=ns.at,
                        dry_run=ns.dry_run,
                        force=ns.force,
                    )
            elif act == "scheduled":
                res = svc.scheduled()
            elif act in ("unschedule", "cancel"):
                res = svc.unschedule(ns.id or [])
            elif act in ("move", "mv"):
                if not ns.folder:
                    raise TumMailError("MISSING_FOLDER", "move requires --folder <destination>")
                res = svc.move(ns.id or [], ns.folder)
            elif act in ("trash", "delete", "rm"):
                res = svc.trash(ns.id or [])
            elif act in ("untrash", "restore"):
                res = svc.untrash(ns.id or [], folder=ns.folder)
            elif act == "purge":
                res = svc.purge(ns.id or [], force=ns.force)
            elif act == "mark":
                res = svc.mark(
                    ns.id or [],
                    read=ns.read,
                    unread=ns.unread,
                    flag=ns.flag,
                    unflag=ns.unflag,
                    complete=ns.complete,
                    importance=ns.importance,
                )
            elif act in ("label", "tag", "categorize"):
                res = svc.label(ns.id or [], add=ns.add, remove=ns.remove)
            elif act in ("junk", "spam"):
                res = svc.junk(ns.id or [], off=ns.off)
            elif act == "folder-create":
                if not ns.name:
                    raise TumMailError("MISSING_NAME", "folder-create requires --name")
                res = svc.folder_create(ns.name, parent=ns.parent)
            elif act == "folder-rename":
                if not ns.folder or not ns.name:
                    raise TumMailError("MISSING_ARG", "folder-rename requires --folder and --name")
                res = svc.folder_rename(ns.folder, ns.name)
            elif act == "folder-delete":
                if not ns.folder:
                    raise TumMailError("MISSING_FOLDER", "folder-delete requires --folder")
                res = svc.folder_delete(ns.folder)
            else:
                raise TumMailError("UNKNOWN_ACTION", f"Unknown action '{ns.action}'. Run: tummail help")
            _emit(res, ns.out)
            return 0
        finally:
            svc.client.close()
    except TumMailError as e:
        _emit({"ok": False, "code": e.code, "action": ns.action, "error": str(e)}, ns.out)
        return 1
    except Exception as exc:
        _emit({"ok": False, "code": "UNEXPECTED_ERROR", "action": ns.action, "error": str(exc)}, ns.out)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
