import io
import sys
import unittest
from pathlib import Path

PROJECT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(PROJECT))

from docx import Document
from openpyxl import load_workbook

from app import app


class AppTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        app.testing = True
        cls.client = app.test_client()

    def test_home_page(self):
        response = self.client.get("/")
        self.assertEqual(response.status_code, 200)
        text = response.get_data(as_text=True)
        for needle in ("小米", "酷态科", "绿联", "品牌关注点图谱", "可点击词云"):
            self.assertIn(needle, text)

    def test_excel_export(self):
        response = self.client.get("/export.xlsx", query_string={"brand": "小米", "keyword": "快充"})
        self.assertEqual(response.status_code, 200)
        workbook = load_workbook(io.BytesIO(response.data))
        sheet = workbook["关注点评论"]
        self.assertEqual(sheet["A1"].value, "评论编号")
        self.assertGreater(sheet.max_row, 1)
        self.assertEqual(sheet.cell(row=2, column=2).value, "小米")

    def test_cloud_png(self):
        response = self.client.get("/cloud.png", query_string={"brand": "绿联"})
        self.assertEqual(response.status_code, 200)
        self.assertTrue(response.data.startswith(b"\x89PNG"))

    def test_offline_word_report(self):
        self.client.get("/")
        with self.client.session_transaction() as session:
            token = session.get("csrf_token")
        response = self.client.post("/report", data={
            "brand": "全部", "mode": "offline", "csrf_token": token,
        })
        self.assertEqual(response.status_code, 200)
        document = Document(io.BytesIO(response.data))
        text = "\n".join(paragraph.text for paragraph in document.paragraphs)
        self.assertIn("充电宝品牌关注点对比分析", text)
        self.assertIn("本地统计报告", text)

    def test_ai_report_requires_key(self):
        self.client.get("/")
        with self.client.session_transaction() as session:
            token = session.get("csrf_token")
        response = self.client.post("/report", data={
            "brand": "全部", "mode": "ai", "api_key": "", "csrf_token": token,
        })
        self.assertEqual(response.status_code, 400)
        self.assertIn("API Key", response.get_json()["error"])


if __name__ == "__main__":
    unittest.main()
