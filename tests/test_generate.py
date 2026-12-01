import tempfile
import unittest
from io import BytesIO
from pathlib import Path
from unittest.mock import patch

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.text.paragraph import Paragraph

from scripts import generate


class GenerateTests(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.directory = Path(directory.name)
        assets = Path(__file__).resolve().parents[1] / "assets"
        for override in (
            patch.object(generate, "load_roster", return_value={}),
            patch.object(generate, "SRC", assets / "感统教案模板.docx"),
            patch.object(generate, "LIB", assets / "活动库.json"),
        ):
            override.start()
            self.addCleanup(override.stop)

    def build(self, content):
        path = self.directory / "nested" / "plan.docx"
        generate.build(content, path, validate=True)
        return path

    def test_unordered_dates_keep_their_times(self):
        content = generate.auto_content(
            "测试儿童", "2026年11月", ["11.4", "11.11", "11.5"],
            times=["9:00-10:00", "10:00-11:00", "11:00-12:00"],
        )
        doc = Document(self.build(content))
        lesson_tables = [doc.tables[i] for i in (2, 3, 5)]
        self.assertEqual(
            [(t.cell(1, 1).text, t.cell(1, 5).text) for t in lesson_tables],
            [("11.4", "9:00-10:00"), ("11.5", "11:00-12:00"), ("11.11", "10:00-11:00")],
        )
        self.assertEqual(len(doc.tables), 8)
        self.assertEqual([s.orientation for s in doc.sections],
                         [WD_ORIENT.PORTRAIT, WD_ORIENT.LANDSCAPE, WD_ORIENT.PORTRAIT])

    def test_adjacent_weeks_merge_but_a_gap_does_not(self):
        for dates, expected in [(["11.4", "11.11"], 1), (["11.4", "11.18"], 2)]:
            with self.subTest(dates=dates):
                content = generate.auto_content("测试儿童", "2026年11月", dates)
                self.assertEqual(len(content["周"]), expected)

    def test_invalid_date_and_missing_time_cannot_generate(self):
        with self.assertRaisesRegex(ValueError, "11.31"):
            generate.auto_content("测试儿童", "2026年11月", ["11.31"])
        with self.assertRaisesRegex(ValueError, "数量必须一致"):
            generate.auto_content("测试儿童", "2026年11月", ["11.4", "11.5"], times=["9:00-10:00"])

    def test_empty_activity_category_cannot_generate(self):
        library = generate.load_lib()
        library[generate.CATS[0]] = []
        with patch.object(generate, "load_lib", return_value=library):
            with self.assertRaisesRegex(ValueError, "感觉统合训练有 0 项"):
                generate.auto_content("测试儿童", "2026年11月", ["11.4"], allow_repeat=True)

    def test_cross_year_header_and_attendance_month_lengths(self):
        for month, date, days in [
            ("2027年1月", "1.1", 31),
            ("2027年2月", "2.1", 28),
            ("2028年2月", "2.29", 29),
            ("2026年11月", "11.1", 30),
        ]:
            with self.subTest(month=month):
                content = generate.auto_content("测试儿童", month, [date])
                doc = Document(self.build(content))
                self.assertEqual(len(doc.tables[-1].rows), 4 + days)
                self.assertTrue(all(not cell.text.strip()
                                    for row in doc.tables[-1].rows[4:] for cell in row.cells[1:]))
                if date == "1.1":
                    self.assertTrue(any("2026年12月28日" in p.text for p in doc.paragraphs))

    def test_age_from_roster_is_validated(self):
        content = generate.auto_content("测试儿童", "2026年11月", ["11.4"])
        with patch.object(generate, "load_roster", return_value={"测试儿童": {"出生日期": "2018-11-02"}}):
            doc = Document(self.build(content))
        self.assertEqual(doc.tables[0].cell(0, 8).text, "7")

    def test_record_table_expands_with_lesson_count(self):
        dates = [f"11.{day}" for day in (3, 4, 10, 11, 17, 18, 24, 25)]
        content = generate.auto_content("测试儿童", "2026年11月", dates)
        record = Document(self.build(content)).tables[-2]
        self.assertEqual((len(record.rows), len(record.columns)), (29, 10))
        self.assertEqual([cell.text for cell in record.rows[1].cells[2:]], dates)

    def test_saved_document_errors_identify_the_table_and_field(self):
        content = generate.auto_content("测试儿童", "2026年11月", ["11.4"])
        source = self.build(content).read_bytes()
        for table, row, column, value, expected in [
            (2, 1, 1, "11.5", "日教案日期"),
            (2, 1, 5, "11:00-12:00", "日教案时间"),
            (2, 4, 4, "独立完成√ 辅助完成□ 未完成□", "感觉统合训练完成情况"),
            (0, 5, 1, "测试签名", "月目标表家长签名应留空"),
            (1, 3, 1, "测试签名", "周计划康复人员签字应留空"),
            (-2, 1, 2, "11.5", "训练记录表第 1 节课的日期"),
            (-2, 2, 2, "1", "训练记录表第 3 行第 1 节课的评分应留空"),
            (-2, 11, 2, "√", "训练记录表第 12 行第 1 节课的训练效果应留空"),
            (-1, 4, 1, "8:30-9:30", "出勤表 11 月 1 日的康复时间应留空"),
        ]:
            with self.subTest(field=expected):
                doc = Document(BytesIO(source))
                doc.tables[table].cell(row, column).text = value
                with self.assertRaisesRegex(ValueError, expected):
                    generate.validate_blank_plan(doc, content, content["儿童"])

        doc = Document(BytesIO(source))
        attendance = doc.tables[-1]._tbl
        attendance.getparent().remove(attendance)
        with self.assertRaisesRegex(ValueError, "实际为 4 张"):
            generate.validate_blank_plan(doc, content, content["儿童"])

        doc = Document(BytesIO(source))
        week = doc.tables[1]._tbl
        while week.getprevious().tag != doc.tables[0]._tbl.tag:
            previous = week.getprevious()
            previous.getparent().remove(previous)
        with self.assertRaisesRegex(ValueError, "缺少第 1 张周计划的基本信息"):
            generate.validate_blank_plan(doc, content, content["儿童"])

        doc = Document(BytesIO(source))
        doc.sections[1].orientation = WD_ORIENT.PORTRAIT
        with self.assertRaisesRegex(ValueError, "第 2 节应为 A4 横向"):
            generate.validate_blank_plan(doc, content, content["儿童"])

        doc = Document(BytesIO(source))
        note = Paragraph(doc.tables[-2]._tbl.getnext().getnext(), doc)
        note.add_run("测试签字")
        with self.assertRaisesRegex(ValueError, "训练记录表家长签字应留空"):
            generate.validate_blank_plan(doc, content, content["儿童"])

    def test_failed_validation_preserves_existing_file_and_legacy_records(self):
        content = generate.auto_content("测试儿童", "2026年11月", ["11.4"])
        path = self.build(content)
        original = path.read_bytes()
        content["周"][0]["教案"][0]["家长同训"]["现场沟通"] = "是"
        with self.assertRaisesRegex(ValueError, "家长同训第 1 项"):
            generate.build(content, path, validate=True)
        self.assertEqual(path.read_bytes(), original)
        self.assertEqual(list(path.parent.iterdir()), [path])

        legacy = path.parent / "record.docx"
        generate.build(content, legacy)
        self.assertIn("是√", Document(legacy).tables[2].cell(11, 1).text)
