import json
import os
import struct
import unittest
import xml.etree.ElementTree as ET
from unittest.mock import patch

from pydantic import ValidationError

from app.main import (
    AnalyzeRequest,
    analyze,
    build_icon_png,
    build_report_html,
    normalize_analysis,
)


class AnalyzeRequestTests(unittest.TestCase):
    def test_rejects_rows_with_mismatched_column_count(self) -> None:
        with self.assertRaises(ValidationError):
            AnalyzeRequest(
                prompt="Summarize",
                headers=["Region", "Sales"],
                rows=[["West"]],
            )

    def test_rejects_oversized_selection(self) -> None:
        with self.assertRaises(ValidationError):
            AnalyzeRequest(
                prompt="Summarize",
                headers=["A"] * 100,
                rows=[[0] * 100 for _ in range(101)],
            )

    def test_rejects_non_finite_numbers(self) -> None:
        with self.assertRaises(ValidationError):
            AnalyzeRequest(prompt="Summarize", headers=["Sales"], rows=[[float("nan")]])


class ReportTests(unittest.TestCase):
    def test_normalizes_and_escapes_model_content(self) -> None:
        analysis = normalize_analysis(
            {
                "title": "<script>alert(1)</script>",
                "summary": "Safe & clear",
                "findings": ["<img src=x onerror=alert(1)>"],
                "caveats": [],
            }
        )

        report = build_report_html(analysis)

        self.assertIn("&lt;script&gt;alert(1)&lt;/script&gt;", report)
        self.assertIn("&lt;img src=x onerror=alert(1)&gt;", report)
        self.assertNotIn("<script>", report)

    def test_rejects_incomplete_model_response(self) -> None:
        with self.assertRaises(ValueError):
            normalize_analysis({"title": "Only a title"})

    def test_analysis_endpoint_builds_escaped_html_from_provider_response(self) -> None:
        provider_response = {
            "choices": [
                {
                    "message": {
                        "content": json.dumps(
                            {
                                "title": "<b>Sales</b>",
                                "summary": "Revenue increased.",
                                "findings": ["Strongest region: West."],
                                "caveats": [],
                            }
                        )
                    }
                }
            ]
        }
        with (
            patch.dict(
                os.environ,
                {
                    "LLM_PROVIDER": "openai",
                    "LLM_API_KEY": "test-key",
                    "LLM_BASE_URL": "https://api.openai.com/v1",
                },
            ),
            patch("app.main.urlopen") as open_url,
        ):
            open_url.return_value.__enter__.return_value.read.return_value = json.dumps(
                provider_response
            ).encode()

            result = analyze(
                AnalyzeRequest(
                    prompt="Summarize sales",
                    headers=["Region", "Revenue"],
                    rows=[["West", 120]],
                )
            )

        self.assertIn("&lt;b&gt;Sales&lt;/b&gt;", result["report_html"])
        self.assertEqual(result["findings"], ["Strongest region: West."])
        self.assertTrue(open_url.called)
        provider_request = open_url.call_args.args[0]
        self.assertEqual(
            provider_request.full_url,
            "https://api.openai.com/v1/chat/completions",
        )

    def test_anthropic_provider_uses_messages_api_and_parses_text_block(self) -> None:
        provider_response = {
            "content": [
                {
                    "type": "text",
                    "text": json.dumps(
                        {
                            "title": "Sales",
                            "summary": "Revenue increased.",
                            "findings": ["Strongest region: West."],
                            "caveats": [],
                        }
                    ),
                }
            ]
        }
        with (
            patch.dict(
                os.environ,
                {
                    "LLM_PROVIDER": "anthropic",
                    "LLM_API_KEY": "test-anthropic-key",
                    "LLM_BASE_URL": "https://api.anthropic.com",
                },
            ),
            patch("app.main.urlopen") as open_url,
        ):
            open_url.return_value.__enter__.return_value.read.return_value = json.dumps(
                provider_response
            ).encode()

            result = analyze(
                AnalyzeRequest(
                    prompt="Summarize sales",
                    headers=["Region", "Revenue"],
                    rows=[["West", 120]],
                )
            )

        provider_request = open_url.call_args.args[0]
        self.assertEqual(
            provider_request.full_url, "https://api.anthropic.com/v1/messages"
        )
        self.assertEqual(
            provider_request.get_header("X-api-key"), "test-anthropic-key"
        )
        self.assertEqual(result["summary"], "Revenue increased.")

    def test_manifest_icon_has_requested_png_dimensions(self) -> None:
        icon = build_icon_png(32)
        self.assertEqual(icon[:8], b"\x89PNG\r\n\x1a\n")
        self.assertEqual(struct.unpack(">2I", icon[16:24]), (32, 32))

    def test_manifest_declares_required_excel_api_set(self) -> None:
        manifest_path = os.path.join(os.path.dirname(__file__), "..", "manifest.xml")
        root = ET.parse(manifest_path).getroot()
        namespace = "{http://schemas.microsoft.com/office/appforoffice/1.1}"
        requirements = root.find(f"{namespace}Requirements")

        self.assertIsNotNone(requirements)
        excel_api = requirements.find(f"{namespace}Sets/{namespace}Set")
        self.assertEqual(excel_api.attrib["Name"], "ExcelApi")
        source = root.find(f"{namespace}DefaultSettings/{namespace}SourceLocation")
        self.assertTrue(source.attrib["DefaultValue"].startswith("https://localhost:8000/"))


if __name__ == "__main__":
    unittest.main()
