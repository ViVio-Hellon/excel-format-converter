"""画面と API(Excel を使わない部分)。"""
from __future__ import annotations

import unittest
from pathlib import Path

from format_converter import config, user_settings
from format_converter.presenters import settings as settings_presenter

from ._web import auth, make_client


class PageTest(unittest.TestCase):
    def setUp(self):
        self.c = make_client()

    def test_pages_open(self):
        for path in ("/convert", "/settings"):
            with self.subTest(path=path):
                r = self.c.get(path)
                self.assertEqual(r.status_code, 200)
                self.assertIn("書式変換", r.get_data(as_text=True))

    def test_home_goes_to_convert(self):
        r = self.c.get("/")
        self.assertIn(r.status_code, (301, 302))
        self.assertTrue(r.headers["Location"].endswith("/convert"))

    def test_convert_screen_has_vba_choices(self):
        html = self.c.get("/convert").get_data(as_text=True)
        for text in ("文字列", "写真(旧書式の位置サイズのまま複製)", "図(オートシェイプ等)", "空けなし", "6行空け",
                     "転記実行", "説明書", "Z512-R01"):
            self.assertIn(text, html)

    def test_api_needs_token(self):
        self.assertEqual(self.c.get("/api/convert/state").status_code, 401)
        self.assertEqual(self.c.get("/api/convert/state", headers=auth()).status_code, 200)


class ConvertApiTest(unittest.TestCase):
    def setUp(self):
        self.c = make_client()

    def post(self, url, body):
        return self.c.post(url, json=body, headers=auth())

    def test_refuses_without_target(self):
        r = self.post("/api/convert/start", {"source": "x.xls"})
        self.assertEqual(r.status_code, 400)
        self.assertEqual(r.get_json()["error"]["message"], "転記対象を1つ以上選択してください。")

    def test_refuses_missing_file(self):
        r = self.post("/api/convert/start", {"source": "/nowhere/旧.xls", "do_text": True})
        self.assertEqual(r.status_code, 404)

    def test_refuses_bad_pitch(self):
        r = self.post("/api/convert/start", {"source": "x.xls", "do_text": True, "pitch": 9})
        self.assertEqual(r.get_json()["error"]["field"], "pitch")

    def test_state_defaults(self):
        st = self.c.get("/api/convert/state", headers=auth()).get_json()
        self.assertEqual(st["defaults"], {"do_text": True, "do_photo": False, "do_shape": False,
                                          "pitch": settings_presenter.default_pitch()})
        self.assertEqual([c["label"] for c in st["pitch_choices"]][:2], ["空けなし", "1行空け"])

    def test_delete_outputs(self):
        out = settings_presenter.output_dir()
        out.mkdir(parents=True, exist_ok=True)
        keep = out / "ほかのファイル.xlsx"
        keep.write_bytes(b"")
        target = out / "転記結果_7-1-2_20261002_093000.xlsx"
        target.write_bytes(b"")
        names = [f["name"] for f in self.c.get("/api/convert/state", headers=auth()).get_json()["outputs"]]
        self.assertIn(target.name, names)
        self.assertNotIn(keep.name, names)
        r = self.post("/api/convert/delete", {"names": [target.name, "../" + keep.name, keep.name]})
        self.assertEqual(r.status_code, 200, r.get_json())
        self.assertFalse(target.exists())
        self.assertTrue(keep.exists())                    # 転記結果_ 以外は消さない

    def test_delete_nothing(self):
        r = self.post("/api/convert/delete", {"names": []})
        self.assertEqual(r.status_code, 404)
        self.assertIn("削除対象の転記済みファイルはありません", r.get_json()["error"]["message"])


class SettingsApiTest(unittest.TestCase):
    def setUp(self):
        self.c = make_client()

    def test_save_pitch(self):
        before = user_settings.get(config.KEY_PITCH, None)
        self.addCleanup(user_settings.save, config.KEY_PITCH, before if before is not None else 2)
        r = self.c.post("/api/settings/save", json={"pitch": 3}, headers=auth())
        self.assertEqual(r.get_json()["pitch"], 3)
        r = self.c.post("/api/settings/save", json={"pitch": 8}, headers=auth())
        self.assertEqual(r.status_code, 400)

    def test_template_must_have_labels(self):
        r = self.c.post("/api/settings/save", json={"template": "/nope/原紙.xlsx"}, headers=auth())
        self.assertEqual(r.status_code, 400)
        self.assertEqual(r.get_json()["error"]["field"], "template")

    def test_bundled_template_is_valid(self):
        self.assertEqual(settings_presenter.template_problems(config.BUNDLED_TEMPLATE), [])

    def test_state_has_sections(self):
        st = self.c.get("/api/settings/state", headers=auth()).get_json()
        titles = [s["title"] for s in st["sections"]]
        self.assertEqual(titles, ["Excel を動かす道具", "原紙と出力先"])
        self.assertIn("log", st)


if __name__ == "__main__":
    unittest.main()
