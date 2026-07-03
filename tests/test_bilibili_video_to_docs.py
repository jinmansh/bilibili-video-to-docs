from __future__ import annotations

import importlib.util
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path


PROJECT_ROOT = Path(__file__).resolve().parents[1]
SCRIPT_PATH = PROJECT_ROOT / "bilibili_video_to_docs.py"
FIXTURE_DIR = PROJECT_ROOT / "tests" / "fixtures"

spec = importlib.util.spec_from_file_location("bilibili_video_to_docs", SCRIPT_PATH)
assert spec and spec.loader
b2d = importlib.util.module_from_spec(spec)
sys.modules[spec.name] = b2d
spec.loader.exec_module(b2d)


class BilibiliVideoToDocsTests(unittest.TestCase):
    def test_extract_bvid_from_url(self) -> None:
        url = "https://www.bilibili.com/video/BV1xx411c7mD/?spm_id_from=333"
        self.assertEqual(b2d.extract_bvid(url), "BV1xx411c7mD")

    def test_default_work_dir_uses_work_root(self) -> None:
        self.assertEqual(b2d.default_work_dir("demo"), b2d.DEFAULT_WORK_ROOT / "demo")

    def test_load_subtitle_file_supports_json_srt_and_vtt(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            json_path = root / "subtitle.json"
            json_path.write_text(
                json.dumps({"body": [{"from": 0, "to": 1.5, "content": "你好，世界"}]}, ensure_ascii=False),
                "utf-8",
            )
            srt_path = FIXTURE_DIR / "sample.srt"
            vtt_path = root / "sample.vtt"
            vtt_path.write_text(
                "WEBVTT\n\n00:00:00.000 --> 00:00:01.000\n这是 VTT 字幕\n",
                "utf-8",
            )

            self.assertEqual(b2d.load_subtitle_file(json_path)[0].text, "你好，世界")
            self.assertEqual(len(b2d.load_subtitle_file(srt_path)), 4)
            self.assertEqual(b2d.load_subtitle_file(vtt_path)[0].text, "这是VTT字幕")

    def test_speaker_modes(self) -> None:
        self.assertEqual(b2d.infer_speaker("为什么要这样做？", host="主持人", guest="嘉宾", speaker_mode="qa"), "主持人")
        self.assertEqual(b2d.infer_speaker("这是一个回答。", host="主持人", guest="嘉宾", speaker_mode="qa"), "嘉宾")
        self.assertEqual(b2d.infer_speaker("任意文本", host="主持人", guest="嘉宾", speaker_mode="single"), "嘉宾")
        self.assertEqual(b2d.infer_speaker("任意文本", host="主持人", guest="嘉宾", speaker_mode="unknown"), "说话人")

    def test_offline_feature_article_contains_qna(self) -> None:
        turns = [
            b2d.Turn("主持人", 0, 1, "为什么要做成公开项目？"),
            b2d.Turn("嘉宾", 2, 4, "因为公开项目可以复用流程，也能让使用者按自己的视频生成文档。"),
        ]
        article = b2d.build_feature_article(
            {"title": "测试视频", "desc": "测试简介"},
            turns,
            host="主持人",
            guest="嘉宾",
            min_chars=60,
            max_chars=300,
        )
        kinds = [kind for kind, _ in article]
        self.assertIn("q", kinds)
        self.assertIn("a", kinds)

    def test_llm_payload_uses_openai_compatible_shape(self) -> None:
        captured: dict = {}
        original = b2d.call_openai_chat_completion

        def fake_call(payload: dict, *, api_key: str, base_url: str) -> str:
            captured["payload"] = payload
            captured["api_key"] = api_key
            captured["base_url"] = base_url
            return json.dumps(
                [
                    {"kind": "lead", "text": "这是一段导语。"},
                    {"kind": "section", "text": "一、测试主题"},
                    {"kind": "q", "text": "为什么要测试？"},
                    {"kind": "a", "text": "因为要确认不会真实访问网络。"},
                ],
                ensure_ascii=False,
            )

        b2d.call_openai_chat_completion = fake_call
        try:
            article = b2d.build_feature_article_with_llm(
                {"title": "测试视频", "desc": "", "url": "https://example.test"},
                [b2d.Turn("主持人", 0, 1, "为什么要测试？"), b2d.Turn("嘉宾", 2, 3, "因为要确认流程。")],
                host="主持人",
                guest="嘉宾",
                min_chars=80,
                max_chars=300,
                api_key="test-key",
                base_url="https://api.example.test/v1",
                model="test-model",
                max_input_chars=1000,
            )
        finally:
            b2d.call_openai_chat_completion = original

        self.assertEqual(captured["api_key"], "test-key")
        self.assertEqual(captured["base_url"], "https://api.example.test/v1")
        self.assertEqual(captured["payload"]["model"], "test-model")
        self.assertEqual(captured["payload"]["messages"][0]["role"], "system")
        self.assertEqual(article[0], ("lead", "这是一段导语。"))

    def test_llm_mode_requires_api_key(self) -> None:
        with self.assertRaisesRegex(RuntimeError, "OPENAI_API_KEY"):
            b2d.build_feature_article_with_llm(
                {"title": "测试视频"},
                [],
                host="主持人",
                guest="嘉宾",
                min_chars=80,
                max_chars=300,
                api_key=None,
                base_url="https://api.example.test/v1",
                model="test-model",
                max_input_chars=1000,
            )

    def test_cli_from_subtitle_generates_expected_outputs(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            output_dir = root / "outputs"
            work_dir = root / "work" / "sample"
            result = subprocess.run(
                [
                    sys.executable,
                    str(SCRIPT_PATH),
                    "--no-fetch",
                    "--from-subtitle",
                    str(FIXTURE_DIR / "sample.srt"),
                    "--host",
                    "主持人",
                    "--guest",
                    "嘉宾",
                    "--output-prefix",
                    "sample",
                    "--output-dir",
                    str(output_dir),
                    "--work-dir",
                    str(work_dir),
                    "--feature-min",
                    "80",
                    "--feature-max",
                    "300",
                ],
                cwd=PROJECT_ROOT,
                text=True,
                capture_output=True,
                check=False,
            )
            self.assertEqual(result.returncode, 0, result.stderr + result.stdout)
            self.assertTrue((output_dir / "sample_逐字对话稿.md").exists())
            self.assertTrue((output_dir / "sample_逐字对话稿.docx").exists())
            self.assertTrue((output_dir / "sample_专题访谈稿.md").exists())
            self.assertTrue((output_dir / "sample_专题访谈稿.docx").exists())
            self.assertTrue((output_dir / "sample_原始转写稿.txt").exists())
            self.assertTrue((work_dir / "video_metadata.json").exists())
            self.assertTrue((work_dir / "asr_segments.json").exists())


if __name__ == "__main__":
    unittest.main()
