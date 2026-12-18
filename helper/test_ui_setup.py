"""Local setup tests using an isolated workspace and no Google API calls."""

import json
from pathlib import Path
from tempfile import TemporaryDirectory
from threading import Thread
import unittest
from unittest.mock import patch
from urllib.error import HTTPError
from urllib.request import Request, urlopen

from grading_model import GradingConfig, default_config, load_config
from ui_server import create_server


class SetupTests(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.helper = self.root / "helper"
        self.helper.mkdir()
        server = create_server(port=0, helper_dir=self.helper)
        self.addCleanup(server.server_close)
        Thread(target=server.serve_forever, daemon=True).start()
        self.addCleanup(server.shutdown)
        self.url = f"http://127.0.0.1:{server.server_port}/api/"

    def request(self, route, body=None, **headers):
        data = json.dumps(body).encode() if body is not None else None
        req = Request(self.url + route, data, {"Content-Type": "application/json", **headers})
        with urlopen(req, timeout=5) as resp:
            return json.load(resp)

    def test_titles(self):
        config = self.helper / "grading_config.json"
        config.write_text('{"title":"OFF585_GradingSheet_2026"}')
        state = self.request("state")
        for title in (state["config"]["title"], default_config(self.root).title,
                      GradingConfig.from_dict({"title": " "}).title):
            self.assertRegex(title, r"^GradingSheet_\d{8}_\d{6}_[a-zA-Z0-9]$")
        self.assertEqual(state["default_xlsx_path"], state["config"]["title"] + ".xlsx")
        config.write_text('{"title":"My gradebook"}')
        self.assertEqual(load_config(config).title, "My gradebook")

    @patch("ui_server.subprocess.run")
    def test_folder(self, run):
        folder = self.root / "Test papers"
        folder.mkdir()
        (folder / "12.pdf").touch()
        (folder / "2.PDF").touch()
        (folder / "nested").mkdir()
        (folder / "nested" / "1.pdf").touch()
        run.return_value.stdout = json.dumps(str(folder))
        result = self.request("choose-folder", {})
        self.assertEqual(result, {"papers_dir": str(folder), "candidates": ["2", "12"]})
        self.assertEqual(result, self.request("discover-candidates", result))
        run.return_value.stdout = '""'
        self.assertEqual(self.request("choose-folder", {}), {})

    def test_upload(self):
        path = self.helper / "credentials.json"
        info = {"type": "service_account", "client_email": "grader@example.com",
                "token_uri": "https://oauth2.googleapis.com/token", "private_key": "invalid"}
        path.write_text("original")
        with self.assertRaises(HTTPError) as error:
            self.request("credentials", info)
        self.assertEqual(error.exception.code, 400)
        self.assertEqual(path.read_text(), "original")
        with patch("gsheet_writer.Credentials.from_service_account_info"):
            with self.assertRaises(HTTPError) as error:
                self.request("credentials", info, Origin="https://example.com")
            self.assertEqual(error.exception.code, 403)
            result = self.request("credentials", info)
        self.assertEqual(result, {"service_account_email": info["client_email"]})
        self.assertEqual(json.loads(path.read_text()), info)
        self.assertEqual(self.request("state")["service_account_email"], info["client_email"])


if __name__ == "__main__":
    unittest.main()
