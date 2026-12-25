import json
import tempfile
import unittest
from pathlib import Path

from generate_dashboard import MARKET_MARKER, load_market_data, parse_market_report


def report(ds, roi="8.9"):
    return f"""
    <table><tr><td>Other summary</td></tr></table>
    <table id="t3">
    <tr><th>日期</th><th colspan="6">Moloco</th><th></th><th colspan="3">大盘</th></tr>
    <tr><th></th><th>DAC</th><th>花费</th><th>GMV</th><th>ROI</th><th>DAC成本</th>
        <th>客单价</th><th></th><th>DAC成本</th><th>24h ROI</th><th>客单价</th></tr>
    <tr data-ds="{ds}"><td>Day</td><td>8</td><td>1,234</td><td>—</td>
        <td>0</td><td>—</td><td>—</td><td></td><td>2.30</td><td>{roi}</td><td>28</td></tr>
    <tr data-ds="{ds}" data-region="欧盟27国" data-country="FR" data-lvl="重点">
        <td>FR</td><td colspan="6">待启动</td><td></td>
        <td>7.01</td><td>10.8</td><td>75.6</td></tr>
    <tr><td>日均</td></tr></table>"""


class MarketTests(unittest.TestCase):
    def test_groups_column_order_colspan_and_missing_values(self):
        day, fr = parse_market_report(report("20261207"))
        self.assertEqual(day["spend"], 1234)
        self.assertEqual(day["moloco"]["roi"], 0)
        self.assertEqual(day["market"]["roi"], 8.9)
        self.assertIsNone(day["market"]["session"])
        self.assertIsNone(fr["moloco"]["roi"])
        self.assertEqual((fr["region"], fr["country"], fr["tier"]), ("欧盟27国", "FR", "重点"))
        self.assertEqual(fr["market"]["cost"], 7.01)
        self.assertEqual(fr["market"]["roi"], 10.8)

    def test_invalid_header_rejected(self):
        with self.assertRaisesRegex(ValueError, "大盘表缺少"):
            parse_market_report(report("20261207").replace("24h ROI", "Sess ROI"))

    def test_overlap_newer_report_wins_and_archives_survive(self):
        with tempfile.TemporaryDirectory() as folder:
            base = Path(folder)
            previous = base / "index.html"
            recent = report("20261207", "4.2")
            day = recent[recent.index('<tr data-ds='):recent.index('<tr><td>日均')]
            recent = recent.replace('<tr><td>日均', day.replace("20261207", "20261208")+'<tr><td>日均')
            path = base / "1-AE合作Moloco近期数据-v1.20261208.html"
            path.write_text(recent)
            (base / "AE合作Moloco近期数据-v1.20261207.html").write_text(report("20261207"))
            rows = load_market_data(base, previous)
            self.assertEqual(len(rows), 4)
            self.assertTrue(all(r["source"] == "20261208" for r in rows))
            self.assertEqual(next(r for r in rows if not r["region"] and r["ds"]=="20261207")["market"]["roi"], 4.2)
            previous.write_text(MARKET_MARKER + json.dumps(rows) + "</script>\n")
            path.unlink()
            self.assertEqual(load_market_data(base, previous), rows)
