from __future__ import annotations

import unittest
from pathlib import Path

from fastapi.testclient import TestClient
from docx import Document

from paper_format_reviser.api import app


class ApiTests(unittest.TestCase):
    def test_health_and_profiles(self) -> None:
        client = TestClient(app)
        health = client.get("/health")
        self.assertEqual(health.status_code, 200)
        self.assertEqual(health.json()["default_profile_id"], "niu-undergrad-thesis")

        profiles = client.get("/profiles")
        self.assertEqual(profiles.status_code, 200)
        self.assertIn("niu-undergrad-thesis", profiles.json()["profiles"])

    def test_desktop_apps_endpoint(self) -> None:
        client = TestClient(app)
        response = client.get("/desktop/apps")
        self.assertEqual(response.status_code, 200)
        data = response.json()
        self.assertIn("apps", data)
        self.assertTrue(any(app["id"] == "default" for app in data["apps"]))

    def test_upload_apply_and_download_revised_docx(self) -> None:
        client = TestClient(app)
        template = Path("data/profiles/niu-undergrad-thesis/template.docx")
        upload = client.post(
            "/documents",
            files={
                "file": (
                    "api-test-template.docx",
                    template.read_bytes(),
                    "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                )
            },
        )
        self.assertEqual(upload.status_code, 200)
        document_id = upload.json()["document_id"]

        analysis = client.post(f"/jobs/analyze/{document_id}")
        self.assertEqual(analysis.status_code, 200)
        job_id = analysis.json()["job_id"]

        applied = client.post(f"/jobs/{job_id}/apply", json={"issue_ids": []})
        self.assertEqual(applied.status_code, 200)
        self.assertEqual(applied.json()["applied_changes"], [])
        revised_id = applied.json()["revised_document_id"]
        self.assertEqual(applied.json()["revised_filename"], "api-test-template_v1.docx")

        download = client.get(f"/documents/{revised_id}/download")
        self.assertEqual(download.status_code, 200)
        self.assertEqual(download.content[:4], b"PK\x03\x04")
        self.assertIn("application/vnd.openxmlformats-officedocument.wordprocessingml.document", download.headers["content-type"])
        self.assertIn("api-test-template_v1.docx", download.headers["content-disposition"])

        downloaded = Path("storage/documents") / "api-test-template_v1.docx"
        doc = Document(str(downloaded))
        self.assertGreater(len(doc.paragraphs), 0)


if __name__ == "__main__":
    unittest.main()
