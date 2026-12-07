"""读取 TRAE 准备的本地语言计划，生成课前 Word 表格。"""
import argparse
from collections import defaultdict
from copy import deepcopy
from datetime import timedelta
import json
from pathlib import Path
from tempfile import TemporaryDirectory

from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml.ns import qn
from docx.shared import Mm, Pt
from docx.table import Table, _Cell

import generate as sensory

CATEGORIES = ("认知训练", "言语和语言训练", "情绪和行为调控训练", "社会适应能力训练")


def required(data, key):
    value = data.get(key)
    if not isinstance(value, str) or not value.strip():
        raise ValueError(f"请填写「{key}」。")
    return value.strip()


def read_lessons(plan):
    month = required(plan, "月份")
    lessons = {}
    for lesson in plan["课次"]:
        date, _, time = sensory.parse_schedule(month, [required(lesson, "日期")],
                                                required(lesson, "时间"), None)[0]
        if date in lessons:
            raise ValueError(f"{date} 重复，每天只能安排一节。")
        activities = lesson["活动"]
        categories = [required(a, "类别") for a in activities]
        if len(categories) != 3 or set(categories) not in (
                set(CATEGORIES[:3]), {CATEGORIES[0], CATEGORIES[1], CATEGORIES[3]}):
            raise ValueError(f"{date} 应安排认知、言语和语言、情绪行为或社会适应各一项。")
        for activity in activities:
            for field in ("名称", "目标", "过程", "教具"):
                required(activity, field)
        lessons[date] = (time, activities)
    if not lessons:
        raise ValueError("至少需要一节课。")
    return sorted(lessons.items())


def goals(lessons):
    grouped = {category: [] for category in CATEGORIES}
    for _, (_, activities) in lessons:
        for activity in activities:
            names = grouped[activity["类别"]]
            if activity["名称"] not in names:
                names.append(activity["名称"])
    return grouped


def goal_text(grouped, include_empty=False):
    return "\n".join(cat + "：" + ("、".join(names) or "本月未安排")
                     for cat, names in grouped.items() if names or include_empty)


def title(doc, text, new_page=False):
    p = doc.add_paragraph()
    p.paragraph_format.page_break_before = new_page
    p.paragraph_format.keep_with_next = True
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(text)
    run.bold = True
    run.font.size = Pt(18)


def form(doc, template, values, heights):
    element = deepcopy(template._tbl)
    doc.element.body.insert_element_before(element, "w:sectPr")
    table = Table(element, doc._body)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for row, fields, height in zip(table.rows, values, heights):
        row.height = Mm(height)
        cells = row._tr.tc_lst
        if len(fields) != len(cells):
            raise ValueError("语言母版列结构不匹配。")
        for tc, value in zip(cells, fields):
            cell = _Cell(tc, table)
            cell.text = value
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def short(date):
    return f"{date.month}.{date.day}"


def render(plan, output):
    lessons = read_lessons(plan)
    name, month = required(plan, "姓名"), required(plan, "月份")
    age = plan.get("年龄", sensory.calc_age(name, month, sensory.load_roster()))
    if type(age) is not int or age < 0:
        raise ValueError("请提供学生的整数周岁，再按年龄选择语言训练难度。")
    teacher, site = plan.get("康复人员", "殷素素"), plan.get("场地", "个训02")
    templates = Document(sensory.ASSETS / "语言教案模板.docx").tables
    doc = Document()
    section = doc.sections[0]
    section.page_width, section.page_height = Mm(210), Mm(297)
    section.left_margin = section.right_margin = Mm(20)
    section.top_margin = section.bottom_margin = Mm(18)
    normal = doc.styles["Normal"]
    normal.font.name = "宋体"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    normal.font.size = Pt(11)
    normal.paragraph_format.space_after = Pt(3)
    summary = goals(lessons)
    title(doc, "小海星康复训练月目标表（语言）")
    form(doc, templates[0], [
        ["儿童情况", "姓名", name, "性别", plan.get("性别", ""), "年龄", str(age)],
        ["", "主要存在的问题：" + plan.get("训练重点", "")],
        ["康复计划", goal_text(summary, True)], ["训练地点", site],
        ["训练指导", plan.get("训练指导", "")], ["家长签名", "", "制定计划日期", month],
        ["康复人员", teacher + "　签字：", "", ""]], [14, 22, 70, 18, 24, 16, 16])
    weeks = defaultdict(list)
    for date, details in lessons:
        weeks[date - timedelta(days=date.weekday())].append((date, details))
    for week in weeks.values():
        title(doc, "小海星康复训练周目标表（语言）", True)
        doc.add_paragraph(f"姓名：{name}　　年龄：{age}岁　　上课日期：" +
                          "、".join(short(date) for date, _ in week))
        form(doc, templates[1], [["康复目标", goal_text(goals(week))], ["完成情况", ""],
                                ["家长签字", ""], ["康复人员", teacher + "　签字："]],
             [75, 44, 18, 18])
        for index, (date, (time, activities)) in enumerate(week):
            phase = ("新授", "复习", "巩固")[min(index, 2)]
            title(doc, "小海星儿童康复训练教案", True)
            materials = dict.fromkeys(a["教具"] for a in activities)
            rows = [["姓名", name, "康复人员", f"{teacher}（{site}）"],
                    ["日期", short(date), "时间", time],
                    ["课程名称", "、".join(a["类别"] for a in activities)],
                    ["教学目标与反馈", "教学目标", "完成情况"]]
            rows.extend([["", a["目标"], "独立完成□ 辅助完成□ 未完成□"] for a in activities])
            rows.extend([["教具准备", "、".join(materials)], ["主要教法", "示范、提示", "主要学法", "模仿、练习"],
                         [f"教学过程（{phase}）"],
                         ["\n".join(f"{i}. {a['名称']}：{a['过程']}" for i, a in enumerate(activities, 1))],
                         ["家长同训", "老师是否现场沟通指导？ 是□ 否□\n家长是否参与教学？ 是□ 否□\n家长签字："]])
            form(doc, templates[2], rows, [10, 10, 12, 10, 15, 15, 15, 12, 12, 10, 52, 22])
    section = doc.add_section(WD_SECTION.NEW_PAGE)
    section.orientation = WD_ORIENT.LANDSCAPE
    section.page_width, section.page_height = Mm(297), Mm(210)
    # 一页至多列八个日期；较密排课按日期拆表，以便纸上评分。
    for start in range(0, len(lessons), 8):
        chunk = lessons[start:start + 8]
        title(doc, "康复训练表（内容及评价）", bool(start))
        doc.add_paragraph(f"姓名：{name}　　年龄：{age}岁　　月份：{month}　　康复人员：{teacher}")
        table = doc.add_table(rows=2, cols=2 + len(chunk))
        table.style = "Table Grid"
        table.cell(0, 0).text = "项目名称"
        table.cell(0, 1).text = "内容"
        dates_header = table.cell(0, 2)
        if len(chunk) > 1:
            dates_header = dates_header.merge(table.cell(0, len(chunk) + 1))
        dates_header.text = "完成情况／日期"
        for col, (date, _) in enumerate(chunk, 2):
            table.cell(1, col).text = short(date)
        for category, names in goals(chunk).items():
            for item in names:
                cells = table.add_row().cells
                cells[0].text, cells[1].text = category, item
        for rating in ("满意", "较好", "一般"):
            cells = table.add_row().cells
            cells[0].text, cells[1].text = "训练效果评价", rating
        doc.add_paragraph("备注：1 独立完成　2 辅助完成　3 未完成　　　　　　家长签字：")
    output.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=output.parent) as folder:
        draft = Path(folder) / "draft.docx"
        doc.save(draft)
        if len(Document(draft).tables) != 1 + len(weeks) + len(lessons) + (len(lessons) + 7) // 8:
            raise ValueError("导出表格数量异常。")
        draft.replace(output)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("plan", type=Path)
    parser.add_argument("--out", type=Path, required=True)
    args = parser.parse_args()
    try:
        if args.out.suffix.lower() != ".docx":
            raise ValueError("输出文件扩展名应为 .docx。")
        render(json.loads(args.plan.read_text(encoding="utf-8-sig")), args.out)
    except (KeyError, TypeError, ValueError, OSError) as error:
        parser.exit(2, f"语言教案生成失败：{error}\n")
