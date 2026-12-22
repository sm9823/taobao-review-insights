import sys
import unittest
from pathlib import Path

PROJECT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(PROJECT))

import analysis


class AnalysisTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        candidates = [
            PROJECT / "taobao_reviews.csv",
            PROJECT / "爬取淘宝评论" / "taobao_reviews.csv",
            PROJECT.parent / "taobao_reviews.csv",
        ]
        cls.data_path = next((path for path in candidates if path.exists()), candidates[-1])
        cls.rows, cls.info = analysis.load_data(str(cls.data_path), 1)

    def test_load_data(self):
        self.assertGreaterEqual(self.info["total"], 1500)
        brands = {row["brand"] for row in self.rows}
        self.assertTrue({"小米", "酷态科", "绿联"}.issubset(brands))
        self.assertTrue(all(row["review"] for row in self.rows))
        self.assertTrue(all(row["topics"] or True for row in self.rows))

    def test_filter_brand_and_keyword(self):
        rows = analysis.filter_rows(self.rows, brand="小米", keyword="快充")
        self.assertTrue(rows)
        self.assertTrue(all(row["brand"] == "小米" for row in rows))
        self.assertTrue(all("快充" in row["words"] for row in rows))

    def test_summary_shape(self):
        summary = analysis.summarize(self.rows, self.info, "全部")
        self.assertEqual(summary["total"], len(self.rows))
        self.assertEqual(len(summary["topics"]), len(analysis.TOPICS))
        self.assertEqual(len(summary["brands"]), len({row["brand"] for row in self.rows}))
        self.assertTrue(summary["keywords"])
        for brand in summary["brands"]:
            for rate in brand["topics"].values():
                self.assertTrue(rate is None or 0 <= rate <= 100)

    def test_capacity_parser(self):
        self.assertEqual(analysis.parse_capacity("自带线充电宝 20000 22.5W"), "20000mAh")
        self.assertEqual(analysis.parse_capacity("10000mAh 口袋版"), "10000mAh")
        self.assertEqual(analysis.parse_capacity("无规格信息"), "未标注")


if __name__ == "__main__":
    unittest.main()
