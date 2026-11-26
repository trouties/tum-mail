import base64
import hashlib
import hmac
import http.server
from pathlib import Path
import socketserver
import struct
import sys
import threading
import unittest

SCRIPTS_DIR = Path(__file__).resolve().parents[1] / "skills" / "tum-mail" / "scripts"
sys.path.insert(0, str(SCRIPTS_DIR))

import tummail  # noqa: E402


def _make_der_cert_with_oid(oid_hex: str) -> bytes:
    """Construct a minimal syntactically valid DER X.509 Certificate outer TLV."""
    tbs = b"\x30\x03\x02\x01\x02"  # SEQUENCE { INTEGER 2 }
    oid_bytes = bytes.fromhex(oid_hex)
    oid_tlv = bytes([0x06, len(oid_bytes)]) + oid_bytes
    sig_alg = bytes([0x30, len(oid_tlv) + 2]) + oid_tlv + b"\x05\x00"
    sig_val = b"\x03\x02\x00\x00"
    inner = tbs + sig_alg + sig_val
    return bytes([0x30, len(inner)]) + inner


class TestMd4AndNtlm(unittest.TestCase):
    def test_rfc1320_md4_vectors(self) -> None:
        vectors = [
            (b"", "31d6cfe0d16ae931b73c59d7e0c089c0"),
            (b"a", "bde52cb31de33e46245e05fbdbd6fb24"),
            (b"abc", "a448017aaf21d8525fc10ae87aa6729d"),
            (b"message digest", "d9130a8164549fe818874806e1c7014b"),
            (b"abcdefghijklmnopqrstuvwxyz", "d79e1c308aa5bbcdeea8ed63df412da9"),
            (
                b"ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789",
                "043f8582f241db351ce627e153e7f0e4",
            ),
            (
                b"12345678901234567890123456789012345678901234567890123456789012345678901234567890",
                "e33b4ddc9c38f2199c3e7b164fcc0536",
            ),
        ]
        for msg, expected in vectors:
            self.assertEqual(tummail.md4_digest(msg).hex(), expected)

    def test_ms_nlmp_ntowfv2_vector(self) -> None:
        # [MS-NLMP] Section 4.2.4.1.1 / 4.2.4.2.1 official test vector
        # User="User", UserDom="Domain", Passwd="Password"
        self.assertEqual(
            tummail.ntowfv2("Password", "User", "Domain").hex(),
            "0c868a403bfd7a93a3001ef22ef02e3f",
        )

    def test_rfc5929_channel_binding(self) -> None:
        cert256 = _make_der_cert_with_oid("2a864886f70d01010b")  # sha256WithRSAEncryption
        expected_256 = hashlib.md5(
            struct.pack("<IIIII", 0, 0, 0, 0, 21 + 32)
            + b"tls-server-end-point:"
            + hashlib.sha256(cert256).digest()
        ).digest()
        self.assertEqual(tummail.compute_tls_server_end_point_cbt(cert256), expected_256)

        cert384 = _make_der_cert_with_oid("2a864886f70d01010c")  # sha384WithRSAEncryption
        expected_384 = hashlib.md5(
            struct.pack("<IIIII", 0, 0, 0, 0, 21 + 48)
            + b"tls-server-end-point:"
            + hashlib.sha384(cert384).digest()
        ).digest()
        self.assertEqual(tummail.compute_tls_server_end_point_cbt(cert384), expected_384)

    def test_type3_mic_cbt_and_z24_lm_when_timestamp_present(self) -> None:
        t1 = tummail.build_ntlm_type1()
        server_chal = bytes.fromhex("0123456789abcdef")
        ts = struct.pack("<Q", 133800000000000000)
        ti = tummail.encode_av_pairs(
            [
                (0x0002, "ADS".encode("utf-16-le")),
                (0x0001, "EXCH01".encode("utf-16-le")),
                (0x0007, ts),
            ]
        )
        t2_flags = 0xA2898205
        t2_hdr = (
            b"NTLMSSP\x00"
            + struct.pack("<I", 2)
            + struct.pack("<HHI", 6, 6, 48)
            + struct.pack("<I", t2_flags)
            + server_chal
            + (b"\x00" * 8)
            + struct.pack("<HHI", len(ti), len(ti), 54)
        )
        t2 = t2_hdr + "ADS".encode("utf-16-le") + ti

        cbt = b"\xAB" * 16
        t3 = tummail.build_ntlm_type3(
            t1,
            t2,
            user="ab12xyz",
            password="SecretPassword!",
            domain="ADS",
            workstation="WORKSTATION",
            target_spn="HTTP/mail.tum.de",
            cbt_md5=cbt,
            client_challenge=b"\x11" * 8,
        )
        self.assertEqual(t3[:8], b"NTLMSSP\x00")
        self.assertEqual(struct.unpack_from("<I", t3, 8)[0], 3)

        lm_len, _, lm_off = struct.unpack_from("<HHI", t3, 12)
        nt_len, _, nt_off = struct.unpack_from("<HHI", t3, 20)
        self.assertEqual(lm_len, 24)
        # Mandatory Z(24) when MsvAvTimestamp is present
        self.assertEqual(t3[lm_off : lm_off + lm_len], b"\x00" * 24)

        nt_resp = t3[nt_off : nt_off + nt_len]
        nt_proof = nt_resp[:16]
        temp = nt_resp[16:]
        # Verify NTProofStr and MIC using server knowledge of password
        rkey = tummail.ntowfv2("SecretPassword!", "ab12xyz", "ADS")
        self.assertEqual(hmac.new(rkey, server_chal + temp, hashlib.md5).digest(), nt_proof)
        sess_key = hmac.new(rkey, nt_proof, hashlib.md5).digest()

        mic = t3[72:88]
        t3_zero = bytearray(t3)
        t3_zero[72:88] = b"\x00" * 16
        expected_mic = hmac.new(sess_key, t1 + t2 + bytes(t3_zero), hashlib.md5).digest()
        self.assertEqual(mic, expected_mic)

        # Verify TargetInfo inside temp contains MsvAvFlags(0x02), MsvAvTargetName, and MsvAvChannelBindings
        pairs = dict(tummail.parse_av_pairs(temp[28:-4]))
        self.assertEqual(struct.unpack("<I", pairs[0x0006])[0] & 0x02, 0x02)
        self.assertEqual(pairs[0x0009].decode("utf-16-le"), "HTTP/mail.tum.de")
        self.assertEqual(pairs[0x000A], cbt)

    def test_keepalive_ntlm_handshake_reuse(self) -> None:
        state = {"type1_count": 0, "type3_count": 0, "authed_calls": 0}
        server_chal = b"\x10\x20\x30\x40\x50\x60\x70\x80"

        class Handler(http.server.BaseHTTPRequestHandler):
            protocol_version = "HTTP/1.1"

            def log_message(self, format, *args) -> None:
                pass

            def do_POST(self) -> None:
                length = int(self.headers.get("Content-Length") or 0)
                _ = self.rfile.read(length)
                auth = self.headers.get("Authorization") or ""
                if not getattr(self, "_ntlm_ok", False):
                    if not auth.startswith("NTLM "):
                        self.send_response(401)
                        self.send_header("WWW-Authenticate", "NTLM")
                        self.send_header("Content-Length", "0")
                        self.end_headers()
                        return
                    raw = base64.b64decode(auth[5:].strip())
                    mtype = struct.unpack_from("<I", raw, 8)[0]
                    if mtype == 1:
                        state["type1_count"] += 1
                        self._t1 = raw
                        ti = tummail.encode_av_pairs([(0x0002, "ADS".encode("utf-16-le")), (0x0007, struct.pack("<Q", 133800000000000000))])
                        t2 = (
                            b"NTLMSSP\x00"
                            + struct.pack("<I", 2)
                            + struct.pack("<HHI", 6, 6, 48)
                            + struct.pack("<I", 0xA2898205)
                            + server_chal
                            + (b"\x00" * 8)
                            + struct.pack("<HHI", len(ti), len(ti), 54)
                            + "ADS".encode("utf-16-le")
                            + ti
                        )
                        self._t2 = t2
                        self.send_response(401)
                        self.send_header("WWW-Authenticate", "NTLM " + base64.b64encode(t2).decode("ascii"))
                        self.send_header("Content-Length", "0")
                        self.end_headers()
                        return
                    if mtype == 3:
                        state["type3_count"] += 1
                        self._ntlm_ok = True
                state["authed_calls"] += 1
                xml_resp = (
                    '<?xml version="1.0" encoding="utf-8"?>'
                    '<s:Envelope xmlns:s="http://schemas.xmlsoap.org/soap/envelope/" '
                    'xmlns:m="http://schemas.microsoft.com/exchange/services/2006/messages" '
                    'xmlns:t="http://schemas.microsoft.com/exchange/services/2006/types">'
                    "<s:Body><m:GetFolderResponse><m:ResponseMessages>"
                    '<m:GetFolderResponseMessage ResponseClass="Success"><m:ResponseCode>NoError</m:ResponseCode>'
                    "<m:Folders/></m:GetFolderResponseMessage></m:ResponseMessages></m:GetFolderResponse></s:Body></s:Envelope>"
                ).encode("utf-8")
                self.send_response(200)
                self.send_header("Content-Type", "text/xml; charset=utf-8")
                self.send_header("Content-Length", str(len(xml_resp)))
                self.end_headers()
                self.wfile.write(xml_resp)

        class Server(socketserver.ThreadingMixIn, http.server.HTTPServer):
            daemon_threads = True

        srv = Server(("127.0.0.1", 0), Handler)
        port = srv.server_address[1]
        th = threading.Thread(target=srv.serve_forever, daemon=True)
        th.start()
        try:
            client = tummail.EwsClient(
                ews_url=f"http://127.0.0.1:{port}/EWS/Exchange.asmx",
                user="ab12xyz",
                password="SecretPassword!",
                domain="ADS",
                win_tz="W. Europe Standard Time",
            )
            client.invoke('<m:GetFolder><m:FolderShape><t:BaseShape>IdOnly</t:BaseShape></m:FolderShape><m:FolderIds/></m:GetFolder>')
            client.invoke('<m:GetFolder><m:FolderShape><t:BaseShape>IdOnly</t:BaseShape></m:FolderShape><m:FolderIds/></m:GetFolder>')
            client.close()
            self.assertEqual(state["type1_count"], 1)
            self.assertEqual(state["type3_count"], 1)
            self.assertEqual(state["authed_calls"], 2)
        finally:
            srv.shutdown()
            srv.server_close()


if __name__ == "__main__":
    unittest.main()
