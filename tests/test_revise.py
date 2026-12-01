import json
import os
import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from docx import Document


ROOT = Path(__file__).resolve().parents[1]
ASSETS = ROOT / "assets"
CATEGORIES = ("感觉统合训练", "生活自理能力训练", "社会适应能力训练")


class ReviseTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.directory = Path(temporary.name)
        self.env = {
            **os.environ,
            "SLP_ASSETS": str(ASSETS),
            "SLP_ROSTER": str(self.directory / "absent-roster.json"),
        }

    def run_cli(self, *args, env=None, succeeds=True):
        result = subprocess.run(
            [sys.executable, str(ROOT / "scripts" / "generate.py"), *args],
            cwd=self.directory,
            env=self.env if env is None else env,
            capture_output=True,
            encoding="utf-8",
            timeout=20,
        )
        if succeeds:
            self.assertEqual(result.returncode, 0, result.stderr)
        else:
            self.assertNotEqual(result.returncode, 0)
            self.assertNotIn("Traceback", result.stderr)
        return result

    def generate_plan(self, *, save=True):
        options = [
            "--name", "测试儿童", "--month", "2026年11月", "--dates", "11.11,11.4",
            "--times", "10:00-11:00,9:00-10:00", "--teacher", "测试教师",
            "--site", "测试训练室", "--out", "original.docx",
        ]
        if save:
            options.extend(("--save-plan", "original.plan.json"))
        self.run_cli(*options)

    def read_plan(self, filename):
        return json.loads((self.directory / filename).read_text(encoding="utf-8"))

    def copy_template(self):
        assets = self.directory / "alternate-assets"
        assets.mkdir()
        shutil.copy(ASSETS / "感统教案模板.docx", assets)
        return assets

    def lessons_in_document(self, filename):
        doc = Document(self.directory / filename)
        return {
            table.cell(1, 1).text: table for table in doc.tables
            if len(table.rows) == 12 and len(table.columns) == 6
        }

    def test_normal_generation_only_saves_a_snapshot_on_request(self):
        self.generate_plan(save=False)
        self.assertTrue((self.directory / "original.docx").is_file())
        self.assertEqual(list(self.directory.glob("*.json")), [])

        self.generate_plan()
        plan = self.read_plan("original.plan.json")
        self.assertEqual(plan["版本"], 1)
        self.assertEqual(plan["姓名"], "测试儿童")
        self.assertEqual(plan["月份"], "2026年11月")
        self.assertEqual(plan["康复人员"], "测试教师")
        self.assertEqual(plan["场地"], "测试训练室")
        self.assertEqual(
            [(lesson["日期"], lesson["时间"]) for lesson in plan["课次"]],
            [("11.4", "9:00-10:00"), ("11.11", "10:00-11:00")],
        )
        for lesson in plan["课次"]:
            self.assertEqual(set(lesson["活动"]), set(CATEGORIES))
            for activity in lesson["活动"].values():
                self.assertTrue({"名称", "描述", "教具"} <= activity.keys())

    def test_changing_time_uses_the_original_activity_snapshots(self):
        self.generate_plan()
        source = self.directory / "original.plan.json"
        original_bytes = source.read_bytes()
        original = self.read_plan(source.name)
        env = {**self.env, "SLP_ASSETS": str(self.copy_template())}

        self.run_cli(
            "revise", source.name, "--out", "revised.docx",
            "--set-time", "11.4=13:00-14:00", env=env,
        )
        revised = self.read_plan("revised.plan.json")
        self.assertEqual(source.read_bytes(), original_bytes)
        original["课次"][0]["时间"] = "13:00-14:00"
        self.assertEqual(revised, original)
        tables = self.lessons_in_document("revised.docx")
        self.assertEqual(tables["11.4"].cell(1, 5).text, "13:00-14:00")
        self.assertEqual(tables["11.11"].cell(1, 5).text, "10:00-11:00")
        for lesson in revised["课次"]:
            table = tables[lesson["日期"]]
            for row, category in enumerate(CATEGORIES, start=4):
                activity = lesson["活动"][category]
                self.assertEqual(table.cell(row, 1).text, activity["名称"])
                self.assertIn(activity["描述"], table.cell(10, 0).text)

    def test_adding_a_lesson_and_replacing_one_activity_updates_only_those_choices(self):
        self.generate_plan()
        original = self.read_plan("original.plan.json")
        category = CATEGORIES[1]
        original_names = {lesson["活动"][category]["名称"] for lesson in original["课次"]}
        library = json.loads((ASSETS / "活动库.json").read_text(encoding="utf-8"))
        replacement = next(item for item in library[category] if item["名称"] not in original_names)

        self.run_cli(
            "revise", "original.plan.json", "--out", "revised.docx", "--save-plan", "next.json",
            "--add-lesson", "11.6=15:00-16:00",
            "--replace-activity", f"11.4={category}={replacement['名称']}",
        )
        self.assertFalse((self.directory / "revised.plan.json").exists())
        revised = self.read_plan("next.json")["课次"]
        self.assertEqual([lesson["日期"] for lesson in revised], ["11.4", "11.6", "11.11"])
        original["课次"][0]["活动"][category] = replacement
        self.assertEqual(revised[0], original["课次"][0])
        self.assertEqual(revised[2], original["课次"][1])
        self.assertEqual(revised[1]["时间"], "15:00-16:00")
        for category in CATEGORIES:
            names = {lesson["活动"][category]["名称"] for lesson in revised}
            self.assertEqual(len(names), len(revised))

        tables = self.lessons_in_document("revised.docx")
        self.assertEqual(tables["11.6"].cell(1, 5).text, "15:00-16:00")
        self.assertEqual(tables["11.4"].cell(5, 1).text, replacement["名称"])
        record = Document(self.directory / "revised.docx").tables[-2]
        self.assertEqual([cell.text for cell in record.rows[1].cells[2:]], ["11.4", "11.6", "11.11"])

    def test_random_replacement_avoids_the_months_existing_choices(self):
        self.generate_plan()
        original = self.read_plan("original.plan.json")
        category = CATEGORIES[2]
        original_names = {lesson["活动"][category]["名称"] for lesson in original["课次"]}

        self.run_cli(
            "revise", "original.plan.json", "--out", "revised.docx",
            "--replace-activity", f"11.11={category}",
        )
        revised = self.read_plan("revised.plan.json")
        replacement = revised["课次"][1]["活动"][category]
        self.assertNotIn(replacement["名称"], original_names)
        original["课次"][1]["活动"][category] = replacement
        self.assertEqual(revised, original)

    def test_adding_a_lesson_requires_permission_to_reuse_activities(self):
        self.generate_plan()
        source = self.read_plan("original.plan.json")["课次"]
        assets = self.copy_template()
        library = {category: [lesson["活动"][category] for lesson in source] for category in CATEGORIES}
        (assets / "活动库.json").write_text(json.dumps(library, ensure_ascii=False), encoding="utf-8")
        env = {**self.env, "SLP_ASSETS": str(assets)}
        request = ("revise", "original.plan.json", "--out", "revised.docx", "--add-lesson", "11.18=9:00-10:00")

        result = self.run_cli(*request, env=env, succeeds=False)
        self.assertIn("--allow-repeat", result.stderr)
        self.assertFalse((self.directory / "revised.docx").exists())
        self.assertFalse((self.directory / "revised.plan.json").exists())
        self.run_cli(*request, "--allow-repeat", env=env)
        revised = self.read_plan("revised.plan.json")["课次"]
        self.assertEqual(revised[:2], source)
        self.assertEqual(revised[2]["日期"], "11.18")
        for category in CATEGORIES:
            self.assertIn(revised[2]["活动"][category], library[category])

    def test_revisions_reject_source_overwrite_and_output_collisions(self):
        self.generate_plan()
        source = self.directory / "original.plan.json"
        original_bytes = source.read_bytes()
        for docx, plan in (
            ("original.plan.json", "invalid.plan.json"),
            ("invalid.docx", "original.plan.json"),
            ("invalid.docx", "invalid.docx"),
        ):
            with self.subTest(docx=docx, plan=plan):
                self.run_cli(
                    "revise", source.name, "--out", docx, "--save-plan", plan, succeeds=False,
                )
                self.assertEqual(source.read_bytes(), original_bytes)
                self.assertFalse((self.directory / "invalid.docx").exists())
                self.assertFalse((self.directory / "invalid.plan.json").exists())

    def test_invalid_revisions_preserve_source_and_do_not_publish_outputs(self):
        self.generate_plan()
        source = self.directory / "original.plan.json"
        original_bytes = source.read_bytes()
        for flag, value, field in (
            ("--set-time", "11.8=12:00-13:00", "11.8"),
            ("--add-lesson", "11.4=12:00-13:00", "11.4"),
            ("--replace-activity", "11.4=生活自理能力训练=不存在的活动", "不存在的活动"),
        ):
            with self.subTest(flag=flag):
                result = self.run_cli(
                    "revise", source.name, "--out", "invalid.docx", flag, value, succeeds=False,
                )
                self.assertIn(field, result.stderr)
                self.assertEqual(source.read_bytes(), original_bytes)
                self.assertFalse((self.directory / "invalid.docx").exists())
                self.assertFalse((self.directory / "invalid.plan.json").exists())
