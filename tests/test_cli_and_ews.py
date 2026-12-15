import base64
import http.server
import io
import json
import os
from pathlib import Path
import socketserver
import struct
import sys
import tempfile
import threading
import unittest
import xml.etree.ElementTree as ET

SCRIPTS_DIR = Path(__file__).resolve().parents[1] / "skills" / "tum-mail" / "scripts"
sys.path.insert(0, str(SCRIPTS_DIR))

import tummail  # noqa: E402


class MockEwsState:
    def __init__(self, expected_password: str = "CorrectPass!") -> None:
        self.expected_password = expected_password
        self.auth_attempts = 0
        self.requests: list[str] = []
        self.last_find = ""
        self.items: dict[str, dict] = {
            "EWS-MSG-1": {
                "id": "EWS-MSG-1",
                "ck": "CK-1",
                "folder": "inbox",
                "subject": "Thesis Seminar Schedule",
                "from_name": "Prof. Example",
                "from_email": "example.prof@tum.de",
                "to": [{"name": "Student User", "email": "student.user@tum.de"}],
                "received": "2026-11-25T10:00:00Z",
                "is_read": False,
                "is_draft": False,
                "flag": "Flagged",
                "categories": ["Thesis"],
                "importance": "High",
                "item_class": "IPM.Schedule.Meeting.Request",
                "body_text": "Dear Student,\n\nPlease see the updated room.\n\nBest regards,\nProf. Example",
                "body_html": "<div>Dear Student,</div>",
                "conv_id": "CONV-1",
                "meeting_start": "2026-12-01T09:00:00Z",
                "meeting_end": "2026-12-01T10:00:00Z",
                "meeting_loc": "Room 01.02",
                "attachments": [
                    {"id": "ATT-1", "name": "syllabus.pdf", "content": base64.b64encode(b"%PDF-1.4\n").decode("ascii"), "ct": "application/pdf", "inline": False}
                ],
            }
        }
        self.next_id = 100


def start_mock_ews(state: MockEwsState):
    class Handler(http.server.BaseHTTPRequestHandler):
        protocol_version = "HTTP/1.1"

        def log_message(self, format, *args) -> None:
            pass

        def do_HEAD(self) -> None:
            self.send_response(401)
            self.send_header("WWW-Authenticate", "Negotiate, NTLM")
            self.send_header("Content-Length", "0")
            self.end_headers()

        def do_POST(self) -> None:
            length = int(self.headers.get("Content-Length") or 0)
            body = self.rfile.read(length).decode("utf-8", errors="replace")
            auth = self.headers.get("Authorization") or ""

            if not getattr(self, "_authed", False):
                if not auth.startswith("NTLM "):
                    self.send_response(401)
                    self.send_header("WWW-Authenticate", "NTLM")
                    self.send_header("Content-Length", "0")
                    self.end_headers()
                    return
                raw = base64.b64decode(auth[5:].strip())
                mtype = struct.unpack_from("<I", raw, 8)[0]
                if mtype == 1:
                    self._t1 = raw
                    ti = tummail.encode_av_pairs([(0x0002, "ADS".encode("utf-16-le")), (0x0007, struct.pack("<Q", 133800000000000000))])
                    t2 = (
                        b"NTLMSSP\x00"
                        + struct.pack("<I", 2)
                        + struct.pack("<HHI", 6, 6, 48)
                        + struct.pack("<I", 0xA2898205)
                        + b"\x11\x22\x33\x44\x55\x66\x77\x88"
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
                    state.auth_attempts += 1
                    nt_len, _, nt_off = struct.unpack_from("<HHI", raw, 20)
                    nt_resp = raw[nt_off : nt_off + nt_len]
                    nt_proof = nt_resp[:16]
                    temp = nt_resp[16:]
                    rkey = tummail.ntowfv2(state.expected_password, "ab12xyz", "ADS")
                    expected_proof = tummail.hmac.new(rkey, b"\x11\x22\x33\x44\x55\x66\x77\x88" + temp, tummail.hashlib.md5).digest()
                    if nt_proof != expected_proof:
                        self.send_response(401)
                        self.send_header("Content-Length", "0")
                        self.end_headers()
                        return
                    self._authed = True

            soap_xml = self._handle_soap(body)
            resp_bytes = soap_xml.encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "text/xml; charset=utf-8")
            self.send_header("Content-Length", str(len(resp_bytes)))
            self.end_headers()
            self.wfile.write(resp_bytes)

        def _wrap(self, inner: str) -> str:
            return (
                '<?xml version="1.0" encoding="utf-8"?>'
                '<s:Envelope xmlns:s="http://schemas.xmlsoap.org/soap/envelope/" '
                'xmlns:m="http://schemas.microsoft.com/exchange/services/2006/messages" '
                'xmlns:t="http://schemas.microsoft.com/exchange/services/2006/types">'
                f"<s:Body>{inner}</s:Body></s:Envelope>"
            )

        def _render_item(self, it: dict, include_body: bool = True, html_body: bool = False) -> str:
            atts_xml = ""
            if it.get("attachments"):
                atts_xml = "<t:Attachments>" + "".join(
                    f'<t:FileAttachment><t:AttachmentId Id="{a["id"]}"/><t:Name>{tummail.esc(a["name"])}</t:Name>'
                    f'<t:ContentType>{a["ct"]}</t:ContentType><t:Size>{len(base64.b64decode(a["content"]))}</t:Size>'
                    f'<t:IsInline>{"true" if a.get("inline") else "false"}</t:IsInline></t:FileAttachment>'
                    for a in it["attachments"]
                ) + "</t:Attachments>"
            cats_xml = ""
            if it.get("categories"):
                cats_xml = "<t:Categories>" + "".join(f"<t:String>{tummail.esc(c)}</t:String>" for c in it["categories"]) + "</t:Categories>"
            defer_xml = ""
            if it.get("send_at"):
                defer_xml = f'<t:ExtendedProperty>{tummail.DEFER_TAG_XML}<t:Value>{it["send_at"]}</t:Value></t:ExtendedProperty>'
            to_xml = "<t:ToRecipients>" + "".join(
                f'<t:Mailbox><t:Name>{tummail.esc(r["name"])}</t:Name><t:EmailAddress>{tummail.esc(r["email"])}</t:EmailAddress></t:Mailbox>'
                for r in it.get("to", [])
            ) + "</t:ToRecipients>"
            body_xml = ""
            if include_body:
                bval = it.get("body_html") if html_body else it.get("body_text")
                bt = "HTML" if html_body else "Text"
                body_xml = f'<t:Body BodyType="{bt}">{tummail.esc(bval or "")}</t:Body><t:UniqueBody BodyType="{bt}">{tummail.esc(bval or "")}</t:UniqueBody>'
            meet_xml = ""
            if it.get("meeting_start"):
                meet_xml = (
                    f'<t:Start>{it["meeting_start"]}</t:Start><t:End>{it["meeting_end"]}</t:End>'
                    f'<t:Location>{tummail.esc(it.get("meeting_loc"))}</t:Location>'
                )
            return (
                f'<t:Message><t:ItemId Id="{it["id"]}" ChangeKey="{it["ck"]}"/>'
                f'<t:Subject>{tummail.esc(it["subject"])}</t:Subject>'
                f'<t:ItemClass>{it.get("item_class", "IPM.Note")}</t:ItemClass>'
                f'<t:IsDraft>{"true" if it.get("is_draft") else "false"}</t:IsDraft>'
                f'<t:IsRead>{"true" if it.get("is_read") else "false"}</t:IsRead>'
                f'<t:HasAttachments>{"true" if it.get("attachments") else "false"}</t:HasAttachments>'
                f'<t:DateTimeReceived>{it.get("received", "2026-11-25T10:00:00Z")}</t:DateTimeReceived>'
                f'<t:From><t:Mailbox><t:Name>{tummail.esc(it.get("from_name"))}</t:Name><t:EmailAddress>{tummail.esc(it.get("from_email"))}</t:EmailAddress></t:Mailbox></t:From>'
                f'{to_xml}<t:Importance>{it.get("importance", "Normal")}</t:Importance>'
                f'<t:Flag><t:FlagStatus>{it.get("flag", "NotFlagged")}</t:FlagStatus></t:Flag>'
                f'<t:ConversationId Id="{it.get("conv_id", "CONV-1")}"/>'
                f'{cats_xml}{atts_xml}{defer_xml}{meet_xml}{body_xml}</t:Message>'
            )

        def _handle_soap(self, body: str) -> str:
            doc = ET.fromstring(body)
            sb = doc.find(".//s:Body", tummail.NS)
            op_el = list(sb)[0]
            op = op_el.tag.split("}")[-1]
            state.requests.append(op)

            if op == "ResolveNames":
                q = tummail.xml_text(op_el, "m:UnresolvedEntry") or ""
                return self._wrap(
                    '<m:ResolveNamesResponse><m:ResponseMessages><m:ResolveNamesResponseMessage ResponseClass="Success">'
                    "<m:ResponseCode>NoError</m:ResponseCode><m:ResolutionSet>"
                    "<t:Resolution><t:Mailbox><t:Name>Student User</t:Name><t:EmailAddress>student.user@tum.de</t:EmailAddress></t:Mailbox>"
                    f'<t:Contact><t:DisplayName>Student User ({tummail.esc(q)})</t:DisplayName><t:Department>Informatics</t:Department></t:Contact>'
                    "</t:Resolution></m:ResolutionSet></m:ResolveNamesResponseMessage></m:ResponseMessages></m:ResolveNamesResponse>"
                )

            if op == "GetFolder":
                fids = []
                for f in op_el.findall(".//m:FolderIds/*", tummail.NS):
                    fid = f.attrib.get("Id", "inbox")
                    fids.append(
                        f'<t:Folder><t:FolderId Id="FID-{fid}"/><t:DisplayName>{fid.capitalize()}</t:DisplayName>'
                        "<t:TotalCount>1</t:TotalCount><t:UnreadCount>1</t:UnreadCount></t:Folder>"
                    )
                return self._wrap(
                    '<m:GetFolderResponse><m:ResponseMessages><m:GetFolderResponseMessage ResponseClass="Success">'
                    f"<m:ResponseCode>NoError</m:ResponseCode><m:Folders>{''.join(fids)}</m:Folders>"
                    "</m:GetFolderResponseMessage></m:ResponseMessages></m:GetFolderResponse>"
                )

            if op == "FindFolder":
                return self._wrap(
                    '<m:FindFolderResponse><m:ResponseMessages><m:FindFolderResponseMessage ResponseClass="Success">'
                    '<m:ResponseCode>NoError</m:ResponseCode><m:RootFolder TotalItemsInView="2"><t:Folders>'
                    '<t:Folder><t:FolderId Id="FID-inbox"/><t:ParentFolderId Id="FID-msgfolderroot"/><t:DisplayName>Inbox</t:DisplayName><t:FolderClass>IPF.Note</t:FolderClass><t:TotalCount>1</t:TotalCount><t:UnreadCount>1</t:UnreadCount></t:Folder>'
                    '<t:Folder><t:FolderId Id="FID-drafts"/><t:ParentFolderId Id="FID-msgfolderroot"/><t:DisplayName>Drafts</t:DisplayName><t:FolderClass>IPF.Note</t:FolderClass><t:TotalCount>0</t:TotalCount><t:UnreadCount>0</t:UnreadCount></t:Folder>'
                    "</t:Folders></m:RootFolder></m:FindFolderResponseMessage></m:ResponseMessages></m:FindFolderResponse>"
                )

            if op == "FindItem":
                state.last_find = body
                p = op_el.find(".//m:ParentFolderIds/*", tummail.NS)
                folder_id = p.attrib.get("Id", "inbox") if p is not None else "inbox"
                has_defer_restr = op_el.find(".//m:Restriction/t:Exists", tummail.NS) is not None
                matched = []
                for it in state.items.values():
                    if folder_id not in (it["folder"], f"FID-{it['folder']}"):
                        continue
                    if has_defer_restr and not it.get("send_at"):
                        continue
                    matched.append(self._render_item(it, include_body=False))
                return self._wrap(
                    '<m:FindItemResponse><m:ResponseMessages><m:FindItemResponseMessage ResponseClass="Success">'
                    f'<m:ResponseCode>NoError</m:ResponseCode><m:RootFolder TotalItemsInView="{len(matched)}" IncludesLastItemInRange="true">'
                    f"<t:Items>{''.join(matched)}</t:Items></m:RootFolder>"
                    "</m:FindItemResponseMessage></m:ResponseMessages></m:FindItemResponse>"
                )

            if op == "GetItem":
                bt = tummail.xml_text(op_el, ".//t:BodyType") or "Text"
                want_mime = tummail.xml_text(op_el, ".//t:IncludeMimeContent") == "true"
                msgs = []
                for iid_el in op_el.findall(".//m:ItemIds/t:ItemId", tummail.NS):
                    iid = iid_el.attrib["Id"]
                    it = state.items.get(iid)
                    if it is None:
                        return self._wrap(
                            '<m:GetItemResponse><m:ResponseMessages><m:GetItemResponseMessage ResponseClass="Error">'
                            '<m:MessageText>Not found</m:MessageText><m:ResponseCode>ErrorItemNotFound</m:ResponseCode>'
                            "</m:GetItemResponseMessage></m:ResponseMessages></m:GetItemResponse>"
                        )
                    if want_mime:
                        raw_eml = base64.b64encode(f"Subject: {it['subject']}\r\n\r\n{it['body_text']}".encode("utf-8")).decode("ascii")
                        msgs.append(
                            f'<t:Message><t:ItemId Id="{it["id"]}" ChangeKey="{it["ck"]}"/><t:Subject>{tummail.esc(it["subject"])}</t:Subject><t:MimeContent>{raw_eml}</t:MimeContent></t:Message>'
                        )
                    else:
                        msgs.append(self._render_item(it, include_body=True, html_body=(bt == "HTML")))
                return self._wrap(
                    '<m:GetItemResponse><m:ResponseMessages><m:GetItemResponseMessage ResponseClass="Success">'
                    f"<m:ResponseCode>NoError</m:ResponseCode><m:Items>{''.join(msgs)}</m:Items>"
                    "</m:GetItemResponseMessage></m:ResponseMessages></m:GetItemResponse>"
                )

            if op == "GetConversationItems":
                nodes = "".join(f"<t:ConversationNode><t:Items>{self._render_item(it)}</t:Items></t:ConversationNode>" for it in state.items.values())
                return self._wrap(
                    '<m:GetConversationItemsResponse><m:ResponseMessages><m:GetConversationItemsResponseMessage ResponseClass="Success">'
                    f"<m:ResponseCode>NoError</m:ResponseCode><m:Conversation><t:ConversationNodes>{nodes}</t:ConversationNodes></m:Conversation>"
                    "</m:GetConversationItemsResponseMessage></m:ResponseMessages></m:GetConversationItemsResponse>"
                )

            if op == "CreateItem":
                state.next_id += 1
                nid = f"EWS-DRAFT-{state.next_id}"
                msg_el = op_el.find(".//m:Items/t:Message", tummail.NS)
                subj = tummail.xml_text(msg_el, "t:Subject") if msg_el is not None else "Re: Thesis Seminar Schedule"
                body_el = msg_el.find("t:Body", tummail.NS) if msg_el is not None else None
                bhtml = body_el.text if body_el is not None and body_el.text else ""
                to_l = [
                    {"name": tummail.xml_text(mb, "t:Name") or "", "email": tummail.xml_text(mb, "t:EmailAddress") or ""}
                    for mb in (msg_el.findall("t:ToRecipients/t:Mailbox", tummail.NS) if msg_el is not None else [])
                ]
                if msg_el is None:
                    # Reply / Forward item
                    to_l = [{"name": "Prof. Example", "email": "example.prof@tum.de"}]
                    bhtml = '<div>Reply text</div><div id="appendonsend"></div><hr><div id="divRplyFwdMsg">Quoted</div>'
                state.items[nid] = {
                    "id": nid,
                    "ck": "CK-NEW",
                    "folder": "drafts",
                    "subject": subj or "",
                    "from_name": "Student User",
                    "from_email": "student.user@tum.de",
                    "to": to_l,
                    "received": "2026-11-26T12:00:00Z",
                    "is_read": True,
                    "is_draft": True,
                    "body_text": bhtml,
                    "body_html": bhtml,
                    "attachments": [],
                }
                return self._wrap(
                    '<m:CreateItemResponse><m:ResponseMessages><m:CreateItemResponseMessage ResponseClass="Success">'
                    f'<m:ResponseCode>NoError</m:ResponseCode><m:Items><t:Message><t:ItemId Id="{nid}" ChangeKey="CK-NEW"/></t:Message></m:Items>'
                    "</m:CreateItemResponseMessage></m:ResponseMessages></m:CreateItemResponse>"
                )

            if op == "CreateAttachment":
                pid = op_el.find(".//m:ParentItemId", tummail.NS).attrib["Id"]
                it = state.items[pid]
                for idx, fa in enumerate(op_el.findall(".//t:FileAttachment", tummail.NS), start=1):
                    it["attachments"].append(
                        {
                            "id": f"ATT-{pid}-{idx}",
                            "name": tummail.xml_text(fa, "t:Name") or "file.bin",
                            "content": tummail.xml_text(fa, "t:Content") or "",
                            "ct": tummail.xml_text(fa, "t:ContentType") or "application/octet-stream",
                        }
                    )
                return self._wrap(
                    '<m:CreateAttachmentResponse><m:ResponseMessages><m:CreateAttachmentResponseMessage ResponseClass="Success">'
                    "<m:ResponseCode>NoError</m:ResponseCode><m:Attachments/></m:CreateAttachmentResponseMessage></m:ResponseMessages></m:CreateAttachmentResponse>"
                )

            if op == "GetAttachment":
                aid = op_el.find(".//t:AttachmentId", tummail.NS).attrib["Id"]
                for it in state.items.values():
                    for a in it.get("attachments", []):
                        if a["id"] == aid:
                            return self._wrap(
                                '<m:GetAttachmentResponse><m:ResponseMessages><m:GetAttachmentResponseMessage ResponseClass="Success">'
                                f'<m:ResponseCode>NoError</m:ResponseCode><m:Attachments><t:FileAttachment><t:Name>{tummail.esc(a["name"])}</t:Name>'
                                f'<t:ContentType>{a["ct"]}</t:ContentType><t:Content>{a["content"]}</t:Content></t:FileAttachment></m:Attachments>'
                                "</m:GetAttachmentResponseMessage></m:ResponseMessages></m:GetAttachmentResponse>"
                            )

            if op == "UpdateItem":
                for chg in op_el.findall(".//t:ItemChange", tummail.NS):
                    iid = chg.find("t:ItemId", tummail.NS).attrib["Id"]
                    it = state.items[iid]
                    for sf in chg.findall(".//t:SetItemField", tummail.NS):
                        uri_el = sf.find("t:FieldURI", tummail.NS)
                        ext_el = sf.find("t:ExtendedFieldURI", tummail.NS)
                        if ext_el is not None:
                            it["send_at"] = tummail.xml_text(sf, ".//t:Value")
                        elif uri_el is not None:
                            uri = uri_el.attrib["FieldURI"]
                            if uri == "item:Subject":
                                it["subject"] = tummail.xml_text(sf, ".//t:Subject") or ""
                            elif uri == "item:Body":
                                it["body_html"] = tummail.xml_text(sf, ".//t:Body") or ""
                                it["body_text"] = it["body_html"]
                            elif uri == "message:IsRead":
                                it["is_read"] = tummail.xml_text(sf, ".//t:IsRead") == "true"
                            elif uri == "item:Categories":
                                it["categories"] = [x.text for x in sf.findall(".//t:String", tummail.NS) if x.text]
                return self._wrap(
                    '<m:UpdateItemResponse><m:ResponseMessages><m:UpdateItemResponseMessage ResponseClass="Success">'
                    "<m:ResponseCode>NoError</m:ResponseCode><m:Items/></m:UpdateItemResponseMessage></m:ResponseMessages></m:UpdateItemResponse>"
                )

            if op == "SendItem":
                iid = op_el.find(".//m:ItemIds/t:ItemId", tummail.NS).attrib["Id"]
                it = state.items[iid]
                if not it.get("send_at"):
                    it["folder"] = "sentitems"
                    it["is_draft"] = False
                return self._wrap(
                    '<m:SendItemResponse><m:ResponseMessages><m:SendItemResponseMessage ResponseClass="Success">'
                    "<m:ResponseCode>NoError</m:ResponseCode></m:SendItemResponseMessage></m:ResponseMessages></m:SendItemResponse>"
                )

            if op == "DeleteItem":
                for el in op_el.findall(".//m:ItemIds/t:ItemId", tummail.NS):
                    state.items.pop(el.attrib["Id"], None)
                return self._wrap(
                    '<m:DeleteItemResponse><m:ResponseMessages><m:DeleteItemResponseMessage ResponseClass="Success">'
                    "<m:ResponseCode>NoError</m:ResponseCode></m:DeleteItemResponseMessage></m:ResponseMessages></m:DeleteItemResponse>"
                )

            if op == "GetUserConfiguration":
                return self._wrap(
                    '<m:GetUserConfigurationResponse><m:ResponseMessages><m:GetUserConfigurationResponseMessage ResponseClass="Success">'
                    "<m:ResponseCode>NoError</m:ResponseCode><m:UserConfiguration/></m:GetUserConfigurationResponseMessage></m:ResponseMessages></m:GetUserConfigurationResponse>"
                )

            raise AssertionError(f"Unhandled mock SOAP op: {op}")

    class Server(socketserver.ThreadingMixIn, http.server.HTTPServer):
        daemon_threads = True

    srv = Server(("127.0.0.1", 0), Handler)
    th = threading.Thread(target=srv.serve_forever, daemon=True)
    th.start()
    return srv, f"http://127.0.0.1:{srv.server_address[1]}/EWS/Exchange.asmx"


def run_cli(args: list[str], stdin_text: str = "") -> tuple[int, dict]:
    buf_out = io.StringIO()
    old_out, old_in = sys.stdout, sys.stdin
    sys.stdout = buf_out
    sys.stdin = io.StringIO(stdin_text)
    try:
        rc = tummail.main(args)
    finally:
        sys.stdout = old_out
        sys.stdin = old_in
    return rc, json.loads(buf_out.getvalue().strip())


class TestCliAndEws(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory()
        self.old_env = {k: os.environ.get(k) for k in ("TUM_MAIL_HOME", "TUM_MAIL_USER", "TUM_MAIL_PASSWORD")}
        os.environ["TUM_MAIL_HOME"] = self.tmp.name
        os.environ.pop("TUM_MAIL_USER", None)
        os.environ.pop("TUM_MAIL_PASSWORD", None)
        self.state = MockEwsState("CorrectPass!")
        self.srv, self.ews_url = start_mock_ews(self.state)

    def tearDown(self) -> None:
        self.srv.shutdown()
        self.srv.server_close()
        for k, v in self.old_env.items():
            if v is None:
                os.environ.pop(k, None)
            else:
                os.environ[k] = v
        self.tmp.cleanup()

    def test_timezone_mapping(self) -> None:
        self.assertEqual(tummail.map_iana_to_windows_tz("Europe/Berlin"), "W. Europe Standard Time")
        self.assertEqual(tummail.map_iana_to_windows_tz("America/New_York"), "Eastern Standard Time")
        self.assertEqual(tummail.map_iana_to_windows_tz("Asia/Tokyo"), "Tokyo Standard Time")

    @unittest.skipUnless(sys.platform == "win32", "Windows Credential Manager only")
    def test_windows_credman_roundtrip(self) -> None:
        target = "tum-mail:https://127.0.0.1:0/unit-test-dummy"
        try:
            tummail._win_cred_write(target, "ab12xyz", "P@ssw0rd-Ümlaut!")
            pair = tummail._win_cred_read(target)
            self.assertEqual(pair, ("ab12xyz", "P@ssw0rd-Ümlaut!"))
        finally:
            tummail._win_cred_delete(target)
            self.assertIsNone(tummail._win_cred_read(target))

    def test_lockout_guard_and_recovery(self) -> None:
        # Configure wrong password (skipping verify)
        rc, res = run_cli(["auth", "setup", "--user", "ab12xyz", "--password-stdin", "--backend", "file", "--no-verify", "--ews", self.ews_url], stdin_text="WrongPass!\n")
        self.assertEqual(rc, 0)
        self.assertTrue(res["ok"])

        # First network call hits 401 -> AUTH_FAILED + writes auth-blocked.json
        rc, res = run_cli(["whoami", "--ews", self.ews_url])
        self.assertEqual(rc, 1)
        self.assertEqual(res["code"], "AUTH_FAILED")
        self.assertEqual(self.state.auth_attempts, 1)

        # Second call MUST block locally before touching server (auth_attempts stays 1!)
        rc, res = run_cli(["whoami", "--ews", self.ews_url])
        self.assertEqual(rc, 1)
        self.assertEqual(res["code"], "AUTH_BLOCKED")
        self.assertEqual(self.state.auth_attempts, 1)

        # Re-saving the exact same wrong password is refused
        rc, res = run_cli(["auth", "setup", "--user", "ab12xyz", "--password-stdin", "--backend", "file", "--ews", self.ews_url], stdin_text="WrongPass!\n")
        self.assertEqual(rc, 1)
        self.assertEqual(res["code"], "SAME_BLOCKED_PASSWORD")

        # Updating with the correct password unblocks and verifies
        rc, res = run_cli(["auth", "setup", "--user", "ab12xyz", "--password-stdin", "--backend", "file", "--ews", self.ews_url], stdin_text="CorrectPass!\n")
        self.assertEqual(rc, 0)
        self.assertTrue(res["verified"])

    def test_full_mail_workflow(self) -> None:
        rc, res = run_cli(["config", "set", "ews", self.ews_url])
        self.assertEqual(rc, 0)
        rc, res = run_cli(["auth", "setup", "--user", "ads\\ab12xyz", "--password-stdin", "--backend", "file"], stdin_text="CorrectPass!\n")
        self.assertEqual(rc, 0)
        self.assertEqual(res["user"], "ab12xyz")

        rc, doc = run_cli(["doctor"])
        self.assertEqual(rc, 0)
        self.assertTrue(doc["serverProbe"]["ntlmAdvertised"])

        rc, tri = run_cli(["triage"])
        self.assertEqual(rc, 0)
        self.assertEqual(tri["unreadCount"], 1)
        ref = tri["unread"][0]["ref"]

        # Read meeting details
        rc, msg = run_cli(["get", "--id", ref])
        self.assertEqual(rc, 0)
        self.assertEqual(msg["message"]["meeting"]["location"], "Room 01.02")

        # Download attachment & export .eml
        dl_dir = Path(self.tmp.name) / "dl"
        rc, dl = run_cli(["download", "--id", ref, "--out-dir", str(dl_dir)])
        self.assertEqual(rc, 0)
        self.assertTrue(Path(dl["files"][0]["path"]).exists())

        rc, exp = run_cli(["export", "--id", ref, "--out-dir", str(dl_dir)])
        self.assertEqual(rc, 0)
        self.assertTrue(exp["files"][0]["path"].endswith(".eml"))

        # Draft via stdin + attachment + dry-run + scheduled send + unschedule
        att_file = Path(self.tmp.name) / "notes.txt"
        att_file.write_text("Meeting notes", encoding="utf-8")
        rc, dr = run_cli(
            ["draft", "--to", "colleague@tum.de", "--subject", "Notes", "--body-stdin", "--attach", str(att_file)],
            stdin_text="Line 1\nLine 2\n",
        )
        self.assertEqual(rc, 0)
        dref = dr["draft"]["ref"]

        rc, dry = run_cli(["send", "--id", dref, "--dry-run"])
        self.assertEqual(rc, 0)
        self.assertEqual(dry["status"], "dry_run")

        rc, sch = run_cli(["send", "--id", dref, "--at", "+2h"])
        self.assertEqual(rc, 0)
        self.assertEqual(sch["status"], "scheduled")

        rc, sch_list = run_cli(["scheduled"])
        self.assertEqual(rc, 0)
        self.assertEqual(sch_list["count"], 1)

        rc, uns = run_cli(["unschedule", "--id", dref])
        self.assertEqual(rc, 0)
        self.assertEqual(uns["status"], "unscheduled")
        self.assertEqual(len(uns["draft"]["attachments"]), 1)

        # Reply + update preserves quoted thread
        rc, rep = run_cli(["reply", "--id", ref, "--body", "Thanks!"])
        self.assertEqual(rc, 0)
        rref = rep["draft"]["ref"]
        rc, upd = run_cli(["update", "--id", rref, "--body", "Updated thanks!"])
        self.assertEqual(rc, 0)
        self.assertEqual(upd["note"], "quoted thread preserved")

        # Purge requires --force
        rc, prg_fail = run_cli(["purge", "--id", rref])
        self.assertEqual(rc, 1)
        self.assertEqual(prg_fail["code"], "CONFIRMATION_REQUIRED")
        rc, prg_ok = run_cli(["purge", "--id", rref, "--force"])
        self.assertEqual(rc, 0)
        self.assertEqual(prg_ok["status"], "purged")

    def test_flagged_filter(self) -> None:
        run_cli(["config", "set", "ews", self.ews_url])
        run_cli(["auth", "setup", "--user", "ab12xyz", "--password-stdin", "--backend", "file"], stdin_text="CorrectPass!\n")

        rc, _ = run_cli(["list", "--flagged"])
        self.assertEqual(rc, 0)
        self.assertIn('PropertyTag="0x1090"', self.state.last_find)
        self.assertNotIn("item:FlagStatus", self.state.last_find)

        rc, res = run_cli(["list", "--query", "from:prof", "--flagged"])
        self.assertEqual(rc, 0)
        self.assertEqual(res["query"], "from:prof isflagged:true")
        self.assertIn("isflagged:true", self.state.last_find)


if __name__ == "__main__":
    unittest.main()
