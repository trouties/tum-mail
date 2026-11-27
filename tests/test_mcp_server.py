import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest

sys.path.insert(0, str(Path(__file__).resolve().parent))
import test_cli_and_ews as helpers  # noqa: E402

SCRIPT_PATH = Path(__file__).resolve().parents[1] / "skills" / "tum-mail" / "scripts" / "tummail.py"


class TestMcpServer(unittest.TestCase):
    def test_mcp_stdio_lifecycle_and_tools(self) -> None:
        state = helpers.MockEwsState("CorrectPass!")
        srv, ews_url = helpers.start_mock_ews(state)
        tmp = tempfile.TemporaryDirectory()
        try:
            env = os.environ.copy()
            env["TUM_MAIL_HOME"] = tmp.name
            env["TUM_MAIL_USER"] = "ab12xyz"
            env["TUM_MAIL_PASSWORD"] = "CorrectPass!"

            # Point config to mock server
            cfg_dir = Path(tmp.name)
            (cfg_dir / "config.json").write_text(json.dumps({"ews": ews_url}), encoding="utf-8")

            requests = [
                {"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {"protocolVersion": "2025-03-26", "capabilities": {}}},
                {"jsonrpc": "2.0", "method": "notifications/initialized"},
                {"jsonrpc": "2.0", "id": 2, "method": "ping"},
                {"jsonrpc": "2.0", "id": 3, "method": "tools/list"},
                {"jsonrpc": "2.0", "id": 4, "method": "tools/call", "params": {"name": "tum_mail_status", "arguments": {"mode": "whoami"}}},
                {"jsonrpc": "2.0", "id": 5, "method": "tools/call", "params": {"name": "tum_mail_list", "arguments": {"unread": True}}},
                {
                    "jsonrpc": "2.0",
                    "id": 6,
                    "method": "tools/call",
                    "params": {"name": "tum_mail_compose", "arguments": {"mode": "draft", "to": "colleague@tum.de", "subject": "MCP Draft", "body": "Hello"}},
                },
            ]
            stdin_payload = "\n".join(json.dumps(r) for r in requests) + "\n"
            proc = subprocess.run(
                [sys.executable, str(SCRIPT_PATH), "mcp"],
                input=stdin_payload,
                capture_output=True,
                text=True,
                encoding="utf-8",
                env=env,
                timeout=15,
            )
            self.assertEqual(proc.returncode, 0, msg=proc.stderr)
            lines = [json.loads(line) for line in proc.stdout.strip().splitlines() if line.strip()]
            self.assertEqual(len(lines), 6)  # notification produces no response

            init_res = lines[0]["result"]
            self.assertEqual(init_res["protocolVersion"], "2025-03-26")
            self.assertEqual(init_res["serverInfo"]["name"], "tum-mail")

            tools = lines[2]["result"]["tools"]
            self.assertEqual(len(tools), 15)
            by_name = {t["name"]: t for t in tools}
            self.assertTrue(by_name["tum_mail_list"]["annotations"]["readOnlyHint"])
            self.assertTrue(by_name["tum_mail_send"]["annotations"]["destructiveHint"])
            self.assertTrue(by_name["tum_mail_purge"]["annotations"]["destructiveHint"])

            whoami_payload = json.loads(lines[3]["result"]["content"][0]["text"])
            self.assertTrue(whoami_payload["ok"])
            self.assertEqual(whoami_payload["user"], "ab12xyz")

            list_payload = json.loads(lines[4]["result"]["content"][0]["text"])
            self.assertEqual(list_payload["count"], 1)

            compose_payload = json.loads(lines[5]["result"]["content"][0]["text"])
            self.assertEqual(compose_payload["status"], "draft_saved")
        finally:
            srv.shutdown()
            srv.server_close()
            tmp.cleanup()

    def test_mcp_protocol_version_negotiation(self) -> None:
        cases = [
            ("2025-06-18", "2025-06-18"),
            ("2025-11-25", "2025-11-25"),
            ("2026-07-28", "2025-11-25"),
        ]
        for requested, expected in cases:
            req = {"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {"protocolVersion": requested, "capabilities": {}}}
            proc = subprocess.run(
                [sys.executable, str(SCRIPT_PATH), "mcp"],
                input=json.dumps(req) + "\n",
                capture_output=True,
                text=True,
                encoding="utf-8",
                timeout=15,
            )
            self.assertEqual(proc.returncode, 0, msg=proc.stderr)
            resp = json.loads(proc.stdout.strip())
            self.assertEqual(resp["result"]["protocolVersion"], expected)


if __name__ == "__main__":
    unittest.main()
