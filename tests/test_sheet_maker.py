# Copyright (c) 2026 离雨 / Muse (GitHub: 3141156041-create)
# SPDX-License-Identifier: MIT · Watermark: MUSE-WM-b8eecdfe-e5e27a19
import base64
import io
import os
import sys
import unittest
import zipfile

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "src"))

from ai_sheet_maker import planner
from ai_sheet_maker.i18n import UI
from ai_sheet_maker.webui import handle_api, render_html
from ai_sheet_maker.xlsx import build_xlsx, col_letter


def parts(spec):
    data = build_xlsx(spec)
    assert data[:2] == b"PK"
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        return {name: z.read(name).decode("utf-8")
                for name in z.namelist()}


class TestPlanner(unittest.TestCase):
    def test_sales_formulas_and_chart(self):
        spec = planner.plan("做一个销售报表，带利润率和柱状图")
        sheet = spec["sheets"][0]
        self.assertEqual(sheet["chart"]["type"], "bar")
        formulas = [c["f"] for row in sheet["rows"] for c in row
                    if isinstance(c, dict)]
        self.assertTrue(any(f.startswith("=C") for f in formulas))
        self.assertTrue(any("SUM" in str(c) for c in sheet["summary"]))
        xml = parts(spec)
        self.assertIn("xl/charts/chart1.xml", xml)
        self.assertIn("<f>C4*D4</f>", xml["xl/worksheets/sheet1.xml"])

    def test_monthly_line_green(self):
        spec = planner.plan("12个月销售趋势表，绿色，折线图")
        self.assertEqual(spec["theme"], "green")
        self.assertEqual(spec["sheets"][0]["chart"]["type"], "line")
        self.assertEqual(len(spec["sheets"][0]["columns"]), 16)

    def test_budget_two_sheets_sumif_pie(self):
        spec = planner.plan("日常记账表，按分类汇总，饼图")
        self.assertEqual(len(spec["sheets"]), 2)
        summary = spec["sheets"][1]
        self.assertEqual(summary["chart"]["type"], "pie")
        self.assertIn("SUMIF", summary["rows"][0][1]["f"])
        xml = parts(spec)
        self.assertIn("dataValidations", xml["xl/worksheets/sheet1.xml"])

    def test_grades_rank_and_rows_count(self):
        spec = planner.plan("学生成绩表，20人，自动排名")
        sheet = spec["sheets"][0]
        self.assertEqual(len(sheet["rows"]), 20)
        self.assertIn("RANK", sheet["rows"][0][6]["f"])

    def test_custom_columns(self):
        spec = planner.plan("表格包含姓名、电话、部门、金额")
        names = [c["name"] for c in spec["sheets"][0]["columns"]]
        self.assertEqual(names, ["姓名", "电话", "部门", "金额"])

    def test_no_chart_and_theme_words(self):
        spec = planner.plan("库存表，紫色，不要图表")
        self.assertEqual(spec["theme"], "purple")
        self.assertNotIn("chart", spec["sheets"][0])
        xml = parts(spec)
        self.assertNotIn("xl/charts/chart1.xml", xml)

    def test_all_examples_generate(self):
        for ex in planner.EXAMPLES:
            spec = planner.plan(ex)
            data = build_xlsx(spec)
            self.assertGreater(len(data), 2000, ex)

    def test_csv_beautify(self):
        spec = planner.plan_from_csv(
            "姓名,语文,数学\n张伟,90,85\n王芳,88,92\n", "成绩表")
        sheet = spec["sheets"][0]
        self.assertEqual(sheet["rows"][0][1], 90)
        self.assertIn("SUM", sheet["summary"][1]["f"])

    def test_model_spec_sanitised(self):
        spec = planner._sanitize_model_spec({
            "title": "测试表",
            "columns": [{"name": "项目", "type": "text"},
                        {"name": "金额", "type": "money"}],
            "rows": [["A", 100], ["B", "=SUM(B4:B4)"],
                     ["C", "=cmd|' /C calc'!A0"]]}, "测试")
        self.assertIsNotNone(spec)
        self.assertEqual(spec["sheets"][0]["rows"][2][1], "")

    def test_preview_shape(self):
        p = planner.preview(planner.plan("销售报表"))
        self.assertTrue(p["columns"] and p["rows"] and p["chart"])
        self.assertEqual(len(p["chart"]["labels"]),
                         len(p["chart"]["values"]))


class TestXlsx(unittest.TestCase):
    def test_col_letter(self):
        self.assertEqual([col_letter(i) for i in (1, 26, 27, 52)],
                         ["A", "Z", "AA", "AZ"])

    def test_workbook_parts_and_watermark(self):
        xml = parts(planner.plan("订单管理表"))
        for name in ("[Content_Types].xml", "xl/workbook.xml",
                     "xl/styles.xml", "xl/worksheets/sheet1.xml"):
            self.assertIn(name, xml)
        self.assertIn("MUSE-WM-b8eecdfe-e5e27a19", xml["docProps/core.xml"])
        self.assertIn("fullCalcOnLoad", xml["xl/workbook.xml"])


class TestWindow(unittest.TestCase):
    def test_generate_api(self):
        status, payload = handle_api("/api/generate", {
            "prompt": "工资表，带实发工资公式", "use_model": False})
        self.assertEqual(status, 200)
        raw = base64.b64decode(payload["data_b64"])
        self.assertEqual(raw[:2], b"PK")
        self.assertTrue(payload["filename"].endswith(".xlsx"))

    def test_i18n_ten_languages_clean_style(self):
        self.assertEqual(len(UI), 10)
        keys = set(UI["zh-CN"])
        for lang, row in UI.items():
            self.assertEqual(set(row), keys, lang)
        html = render_html()
        self.assertIn("#f5f5f7", html)
        for bad in ("linear-gradient", "backdrop-filter", "App Store",
                    "苹果商店"):
            self.assertNotIn(bad, html)


if __name__ == "__main__":
    unittest.main()


class TestEditorAndTemplates(unittest.TestCase):
    def test_template_catalog_all_generate(self):
        self.assertEqual(len(planner.TEMPLATE_CATALOG), 27)
        names = set()
        for _cat, name, prompt in planner.TEMPLATE_CATALOG:
            spec = planner.plan(prompt)
            self.assertGreater(len(build_xlsx(spec)), 2000, name)
            names.add(spec["sheets"][0]["name"])
        # every catalog entry reaches its own template (custom aside)
        self.assertGreaterEqual(len(names), 25)

    def test_new_template_keywords(self):
        cases = {"报价单": "报价单", "员工排班表": "排班表",
                 "课程表": "课程表", "固定资产台账": "固定资产",
                 "利润表": "利润表", "旅行预算": "旅行预算",
                 "水电费": "水电费", "购物清单": "购物清单",
                 "供应商名录": "供应商", "读书清单": "读书清单"}
        for prompt, sheet_name in cases.items():
            self.assertEqual(planner.plan(prompt)["sheets"][0]["name"],
                             sheet_name, prompt)

    def test_editor_roundtrip_edited_cells(self):
        doc = planner.editor_spec(planner.plan("销售报表"))
        sheet = doc["sheets"][0]
        sheet["rows"][0][2] = 100
        sheet["rows"][0][4] = {"f": "=C4*D4", "v": 19900}
        sheet["rows"].append(["新增行", "数码", 5, 10,
                              {"f": "=C14*D14", "v": 50}, 6,
                              {"f": "=E14-C14*F14", "v": 20},
                              {"f": "=IF(E14=0,0,G14/E14)", "v": 0.4}])
        sheet["cell_styles"] = {"4:0": {"bold": True, "fill": "FFF3CD",
                                        "align": "center"}}
        spec = planner.spec_from_editor(doc)
        xml = parts(spec)
        body = xml["xl/worksheets/sheet1.xml"]
        self.assertIn("<f>C4*D4</f>", body)
        self.assertIn("新增行", body)
        self.assertIn("FFFFF3CD", xml["xl/styles.xml"])

    def test_editor_rejects_dangerous_formula(self):
        doc = {"sheets": [{"name": "表", "title": "表",
                           "columns": [{"name": "A", "type": "text"}],
                           "rows": [["=cmd|' /C calc'!A0"],
                                    ["=[Book1]Sheet1!A1"]]}]}
        spec = planner.spec_from_editor(doc)
        self.assertEqual(spec["sheets"][0]["rows"], [])  # cleaned + trimmed

    def test_export_api_and_grid_html(self):
        status, payload = handle_api("/api/generate", {
            "prompt": "报价单", "use_model": False})
        self.assertEqual(status, 200)
        self.assertIn("doc", payload)
        doc = payload["doc"]
        doc["sheets"][0]["rows"][0][2] = 3
        status, out = handle_api("/api/export", {"doc": doc})
        self.assertEqual(status, 200)
        self.assertEqual(base64.b64decode(out["data_b64"])[:2], b"PK")
        html = render_html()
        for marker in ('id="grid"', 'id="fx"', 'id="toolbar"',
                       'id="tpl-grid"', "insertRow", "sortRows",
                       "SUMIF", "materializeSummary"):
            self.assertIn(marker, html)


class TestImport(unittest.TestCase):
    def test_import_generated_roundtrip(self):
        from ai_sheet_maker import importer
        data = build_xlsx(planner.plan("日常记账表，按分类汇总"))
        doc, info = importer.import_file(data, "记账.xlsx")
        self.assertEqual(info["sheets"], 2)
        sheet = doc["sheets"][0]
        self.assertEqual(sheet["title"], "日常记账表")
        self.assertIn("分类", sheet["validations"])
        self.assertIn("SUM", sheet["summary"][3]["f"])
        # edit then save back
        sheet["rows"][0][3] = 123
        out = build_xlsx(planner.spec_from_editor(doc))
        self.assertEqual(out[:2], b"PK")

    def test_import_plain_xlsx_formula_shift(self):
        # plain sheet crafted with openpyxl when available
        try:
            import openpyxl
        except ImportError:
            self.skipTest("openpyxl not available")
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "数据"
        ws.append(["姓名", "数量", "单价", "金额"])
        ws.append(["张伟", 3, 10, "=B2*C2"])
        ws.append(["合计", "", "", "=SUM(D2:D2)"])
        buf = io.BytesIO()
        wb.save(buf)
        from ai_sheet_maker import importer
        doc, info = importer.import_file(buf.getvalue(), "plain.xlsx")
        sheet = doc["sheets"][0]
        self.assertEqual(sheet["title"], "plain")
        self.assertEqual([c["name"] for c in sheet["columns"]],
                         ["姓名", "数量", "单价", "金额"])
        self.assertEqual(sheet["rows"][0][3]["f"], "=B4*C4")
        self.assertEqual(sheet["summary"][3]["f"], "=SUM(D4:D4)")

    def test_import_csv_and_api(self):
        from ai_sheet_maker import importer
        doc, info = importer.import_file(
            "姓名,语文,数学\n张伟,90,85\n王芳,88,92\n".encode(),
            "成绩.csv")
        self.assertEqual(info["format"], "csv")
        self.assertEqual(doc["sheets"][0]["rows"][0][1], 90)
        status, payload = handle_api("/api/import", {
            "filename": "成绩.csv",
            "data_b64": base64.b64encode(
                "姓名,语文\n张伟,90\n".encode()).decode()})
        self.assertEqual(status, 200)
        self.assertIn("doc", payload)
        html = render_html()
        for marker in ('id="dropzone"', 'id="file-input"',
                       'data-page="upload"', "/api/import",
                       "importFile"):
            self.assertIn(marker, html)

    def test_import_rejects_bad_files(self):
        from ai_sheet_maker import importer
        with self.assertRaises(ValueError):
            importer.import_file(b"not a zip", "x.xlsx")
        with self.assertRaises(ValueError):
            importer.import_file(b"hello", "x.doc")
        with self.assertRaises(ValueError):
            importer.import_file(b"", "x.csv")
