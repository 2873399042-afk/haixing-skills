import json
import sys
import tempfile
import unittest
from copy import deepcopy
from pathlib import Path

from docx import Document

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
import language


class LanguagePlanTest(unittest.TestCase):
    def setUp(self):
        guide = (ROOT / "references/语言教案.md").read_text(encoding="utf-8")
        self.plan = json.loads(guide.split("```json\n")[1].split("```")[0])
        self.lesson = self.plan["课次"][0]

    def test_week_boundaries_and_time_pairing(self):
        self.plan["训练重点"] = "旧计划中的个性化文字"
        self.plan["课次"] = [dict(deepcopy(self.lesson), 日期=date, 时间=time)
                            for date, time in [("12.14", "11:00-12:00"), ("12.13", "9:00-10:00"),
                                               ("12.8", "14:00-15:00"), ("12.11", "10:00-11:00")]]
        for lesson, content in zip(self.plan["课次"], ("复习借笔", "学习归还", "学习借笔", "学习道谢")):
            lesson["活动"][1]["过程"] = content
        with tempfile.TemporaryDirectory() as folder:
            out = Path(folder) / "language.docx"
            language.render(self.plan, out)
            doc = Document(out)
            self.assertEqual(len(doc.tables), 8)
            self.assertEqual(len(doc.sections), 2)
            self.assertEqual(doc.tables[0].cell(1, 1).text,
                             "主要存在的问题：认知、言语和语言、社会适应、情绪和行为")
            self.assertEqual(doc.tables[0].cell(6, 0).text, "康复人员")
            self.assertEqual(doc.tables[0].cell(6, 1).text, "")
            for index in (1, 5):
                self.assertEqual(doc.tables[index].cell(3, 1).text, "殷素素")
                self.assertEqual(doc.tables[index].cell(2, 0).text, "家长签字")
            for index, date, time, content in [(2, "12.8", "14:00-15:00", "学习借笔"),
                                            (3, "12.11", "10:00-11:00", "学习道谢"),
                                            (4, "12.13", "9:00-10:00", "学习归还"),
                                            (6, "12.14", "11:00-12:00", "复习借笔")]:
                t = doc.tables[index]
                self.assertEqual(t.cell(9, 0).text, "教学过程")
                for expected in (date, time, content, "殷素素"):
                    self.assertIn(expected, t._tbl.xml)
            self.assertEqual(doc.tables[-1].cell(2, 2).text, "")

    def test_duplicate_day(self):
        self.plan["课次"].append(deepcopy(self.lesson))
        with self.assertRaisesRegex(ValueError, "每天只能"):
            language.read_lessons(self.plan)

    def test_project_names_match_week_and_daily_tables(self):
        self.lesson["活动"][0]["目标"] = "旧计划中不同的教学目标描述"
        second_lesson = deepcopy(self.lesson)
        second_lesson["日期"] = "12.10"
        second_lesson["活动"][0]["名称"] = "按形状找卡片"
        second_lesson["活动"][0]["过程"] = "老师示范找出圆形卡片，再请学生按指令找出正方形。"
        self.plan["课次"].append(second_lesson)
        with tempfile.TemporaryDirectory() as folder:
            out = Path(folder) / "language.docx"
            language.render(self.plan, out)
            _, week, first_day, second_day, _ = Document(out).tables
            self.assertEqual(week.cell(0, 1).text.splitlines(), [
                "认知训练：按颜色取笔、按形状找卡片",
                "言语和语言训练：开口借笔",
                "社会适应能力训练：轮流画线",
            ])
            for day, lesson in zip((first_day, second_day), self.plan["课次"]):
                activities = lesson["活动"]
                self.assertEqual([day.cell(row, 1).text for row in range(4, 7)],
                                 [activity["名称"] for activity in activities])
                self.assertEqual(day.cell(10, 0).text.splitlines(), [
                    f"{index}. {activity['名称']}：{activity['过程']}"
                    for index, activity in enumerate(activities, 1)
                ])
