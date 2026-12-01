#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
小海星感统教案自动生成器
=========================
用法：
    python3 scripts/generate.py --help
    python3 scripts/generate.py 内容.json 输出.docx

原理：以 感统教案模板.docx 为唯一母版，复制其中的段落/表格 XML 后原位填字，
      不新建表格样式、不改字号、不改列宽，因此格式与模板一致。
      唯一按“已填写样例”调整的三处（可用下方常量关闭）：
        LABEL_LESSON  : 教案表首列标签用「教学对象 / 教学日期」（样例 3/3）
        RECORD_TITLE  : 记录表标题用「康复训练记录（内容及评价）」
        RECORD_DYNAMIC: 记录表日期列 = 实际周数（每类训练 4 行）
      勾选符统一为 □ + √。

内容 JSON 结构（缺省字段自动留空）：
{
  "儿童": {"姓名": "徐逸", "性别": "男", "年龄": "7",
            "主要问题": "感觉统合，生活自理能力，社会适应能力"},
  "月份": "2026年11月",
  "康复人员": "殷素素",
  "场地": "感统室01",
  "月计划": {
    "感觉统合训练": ["小小投弹手", "比比谁跳的远"],
    "生活自理能力训练": ["小推车", "观察穿珠"],
    "社会适应能力训练": ["积木排序", "闯关达人"]
  },
  "周": [
    {"日期": "11.4", "时间": "10:20-11:20",
     "周目标": {"感觉统合训练": ["小小投弹手"], "生活自理能力训练": ["小推车"],
                "社会适应能力训练": ["积木排序"]},
     "完成情况": ["项目基本完成", "与老师配合度有待加强", ""],
     "教案": [
       {"日期": "11.4", "时间": "10:20-11:20",
        "教学目标": ["小小投弹手", "小推车", "积木排序"],
        "完成评价": ["辅助完成", "辅助完成", "辅助完成"],
        "教具": "卡片、玩教具、积木、泡泡、零食",
        "教法": "讲授、示范", "学法": "游戏、模仿",
        "过程": [{"名称": "小小投弹手", "描述": "老师先准备好沙包……"}],
        "家长同训": {"现场沟通": "否", "参与教学": "否"},
        "记录评分": {"小小投弹手": "2"}
       }
     ]}
  ],
  "记录效果": {"满意": ["√"], "较好": [], "一般": []},
  "康复内容": "感觉统合训练"
}
"""
import argparse
import calendar
import copy
import datetime
import json
import os
import random
import re
import sys
import tempfile
from pathlib import Path

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph

_HERE = Path(__file__).resolve().parent.parent
if (_HERE / "assets" / "感统教案模板.docx").exists():          # skill 布局
    ASSETS = Path(os.environ.get("SLP_ASSETS", _HERE / "assets"))
    SRC = ASSETS / "感统教案模板.docx"
    LIB = ASSETS / "活动库.json"
    ROSTER = Path(os.environ.get("SLP_ROSTER", ASSETS / "儿童名册.json"))
else:                                                          # 工作区布局
    SRC = _HERE / "感统教案模板.docx"
    LIB = _HERE / "知识库" / "活动库.json"
    ROSTER = Path(os.environ.get("SLP_ROSTER", _HERE / "知识库" / "儿童名册.json"))

LABEL_LESSON = True     # 教案表首列：教学对象 / 教学日期（False 则用模板的 姓名 / 日期）
RECORD_TITLE = True     # 记录表标题：康复训练记录（内容及评价）
RECORD_DYNAMIC = True   # 记录表日期列 = 实际周数，每类训练 4 行
RECORD_TOTAL_W = 14598  # 记录表总宽（twips），与模板一致
RECORD_ROW_PER_CAT = 4  # 每类训练的明细行数（样例口径）

CATS = ["感觉统合训练", "生活自理能力训练", "社会适应能力训练"]
PLAN_VERSION = 1
FILL_ATTENDANCE = False  # 出勤记录表由人工填写：只生成空白表（月份/姓名/日期已就位），不填上课记录
VERDICTS = {"独立完成": ("√", "□", "□"), "辅助完成": ("□", "√", "□"),
            "未完成": ("□", "□", "√")}


# ---------------------------------------------------------------- 基础工具
def clone(el):
    return copy.deepcopy(el)


def _new_run(proto_rpr=None):
    r = OxmlElement("w:r")
    if proto_rpr is not None:
        r.append(copy.deepcopy(proto_rpr))
    return r


def set_p_text(p, text, proto_rpr=None):
    """把段落文字整体替换，保留第一个 run 的 rPr（字号/字体不动）。"""
    runs = p.findall(qn("w:r"))
    if not runs:
        r = _new_run(proto_rpr)
        p.append(r)
        runs = [r]
    keep = runs[0]
    for r in runs[1:]:
        p.remove(r)
    for child in list(keep):
        if child.tag != qn("w:rPr"):
            keep.remove(child)
    t = OxmlElement("w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = "" if text is None else str(text)
    keep.append(t)


def cell_ps(tc):
    return tc.findall(qn("w:p"))


def write_cell(tc, lines, proto_rpr=None):
    """按行写入单元格：复用原段落 pPr，段落不够时克隆首段。"""
    if isinstance(lines, str):
        lines = [lines]
    elif not isinstance(lines, (list, tuple)):
        lines = [str(lines)]
    lines = list(lines) or [""]
    ps = cell_ps(tc)
    if not ps:
        p = OxmlElement("w:p")
        tc.append(p)
        ps = [p]
    proto_p = copy.deepcopy(ps[0])
    while len(ps) < len(lines):
        ps[-1].addnext(copy.deepcopy(proto_p))
        ps = cell_ps(tc)
    for i, line in enumerate(lines):
        set_p_text(ps[i], line, proto_rpr)
    for p in ps[len(lines):]:
        tc.remove(p)


def tcs_of(tr):
    return tr.findall(qn("w:tc"))


# ------------------------------------------------------------ 分页保护
PPR_ORDER = ["w:pStyle", "w:keepNext", "w:keepLines", "w:pageBreakBefore", "w:framePr",
             "w:widowControl", "w:numPr", "w:suppressLineNumbers", "w:pBdr", "w:shd",
             "w:tabs", "w:suppressAutoHyphens", "w:kinsoku", "w:wordWrap",
             "w:overflowPunct", "w:topLinePunct", "w:autoSpaceDE", "w:autoSpaceDN",
             "w:bidi", "w:adjustRightInd", "w:snapToGrid", "w:spacing", "w:ind",
             "w:contextualSpacing", "w:mirrorIndents", "w:suppressOverlap", "w:jc",
             "w:textDirection", "w:textAlignment", "w:textboxTightWrap", "w:outlineLvl",
             "w:divId", "w:cnfStyle", "w:rPr", "w:sectPr", "w:pPrChange"]
TRPR_ORDER = ["w:cnfStyle", "w:divId", "w:gridBefore", "w:gridAfter",
              "w:wBefore", "w:wAfter", "w:cantSplit", "w:trHeight",
              "w:tblHeader", "w:tblCellSpacing", "w:jc", "w:hidden",
              "w:ins", "w:del", "w:trPrChange"]


def _ensure_child(parent, tag, order):
    """按 OOXML 规定顺序插入子元素（顺序错会被 Word/WPS 直接忽略）。"""
    for old in parent.findall(qn(tag)):
        parent.remove(old)
    new = OxmlElement(tag)
    rank = order.index(tag)
    for i, child in enumerate(parent):
        name = "w:" + child.tag.split("}")[1]
        if name in order and order.index(name) > rank:
            parent.insert(i, new)
            return
    parent.append(new)


def keep_next(p):
    """段落「与下段同页」：标题不会被甩到下一页。"""
    pPr = p.find(qn("w:pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        p.insert(0, pPr)
    _ensure_child(pPr, "w:keepNext", PPR_ORDER)


def page_break_before(p):
    """强制分页：该标题另起一页。"""
    pPr = p.find(qn("w:pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        p.insert(0, pPr)
    _ensure_child(pPr, "w:pageBreakBefore", PPR_ORDER)


# ------------------------------------------------------------ 名册 / 计龄
def load_roster():
    try:
        data = json.loads(ROSTER.read_text(encoding="utf-8"))
        return data.get("儿童", {})
    except (FileNotFoundError, json.JSONDecodeError):
        return {}


def calc_age(name, month, roster):
    """按计划月 1 日计算周岁：出生未到则减 1（与样例中徐逸 7 岁一致）。"""
    info = roster.get(str(name).strip())
    if not info:
        return None
    try:
        by, bm, bd = [int(x) for x in str(info["出生日期"]).replace("-", "/").split("/")]
        digits = "".join(c if c.isdigit() else " " for c in str(month)).split()
        py, pm = int(digits[0]), int(digits[1])
    except (KeyError, ValueError, IndexError):
        return None
    age = py - by
    if pm < bm or (pm == bm and bd > 1):
        age -= 1
    return age if age > 0 else None


def _make_tiny(p):
    """把空段落压成 1pt 行高（几乎不占版面）。"""
    pPr = p.find(qn("w:pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        p.insert(0, pPr)
    sp = pPr.find(qn("w:spacing"))
    if sp is None:
        sp = OxmlElement("w:spacing")
        pPr.append(sp)
    sp.set(qn("w:line"), "20")
    sp.set(qn("w:lineRule"), "exact")
    sp.set(qn("w:before"), "0")
    sp.set(qn("w:after"), "0")
    rPr = pPr.find(qn("w:rPr"))
    if rPr is None:
        rPr = OxmlElement("w:rPr")
        pPr.append(rPr)
    for tag in ("w:sz", "w:szCs"):
        e = rPr.find(qn(tag))
        if e is None:
            e = OxmlElement(tag)
            rPr.append(e)
        e.set(qn("w:val"), "2")


def shrink_sect_paragraphs(doc):
    """承载分节符的空段、文末空段都压成 1pt，避免它们自己挤出一页空白。"""
    for p in doc.element.body.iter(qn("w:p")):
        pPr = p.find(qn("w:pPr"))
        if pPr is not None and pPr.find(qn("w:sectPr")) is not None:
            _make_tiny(p)
    kids = list(doc.element.body.iterchildren())
    if len(kids) >= 2 and kids[-1].tag == qn("w:sectPr") and kids[-2].tag == qn("w:p"):
        _make_tiny(kids[-2])


def strip_pagination(doc):
    """清掉历史遗留（顺序放错的）分页标记，便于按正确顺序重建。"""
    for pPr in doc.element.body.iter(qn("w:pPr")):
        for tag in ("w:keepNext", "w:pageBreakBefore"):
            for old in pPr.findall(qn(tag)):
                pPr.remove(old)
    for trPr in doc.element.body.iter(qn("w:trPr")):
        for tag in ("w:cantSplit", "w:tblHeader"):
            for old in trPr.findall(qn(tag)):
                trPr.remove(old)


def protect_tables(doc, header_rows=2):
    """标题与表头同页 + 整表不跨页拆开 + 表头跨页重复 + 单行不被拆断。"""
    prev_p = None
    for ch in doc.element.body.iterchildren():
        if ch.tag == qn("w:p"):
            prev_p = ch
        elif ch.tag == qn("w:tbl"):
            if prev_p is not None:
                keep_next(prev_p)
            trs = ch.findall(qn("w:tr"))
            for i, tr in enumerate(trs):
                trPr = tr.find(qn("w:trPr"))
                if trPr is None:
                    trPr = OxmlElement("w:trPr")
                    tr.insert(0, trPr)
                _ensure_child(trPr, "w:cantSplit", TRPR_ORDER)
                if i == 0:
                    _ensure_child(trPr, "w:tblHeader", TRPR_ORDER)
                if i < len(trs) - 1:   # 除最后一行外全部「与下段同页」→ 整表不被拦腰切断
                    for p in tr.iter(qn("w:p")):
                        keep_next(p)
            prev_p = None


def tr_of(tbl_el):
    return tbl_el.findall(qn("w:tr"))


def grid_cols(tbl_el):
    return tbl_el.tblGrid.findall(qn("w:gridCol"))


def set_span(tc, span):
    tcPr = tc.tcPr
    gs = tcPr.find(qn("w:gridSpan"))
    if gs is None:
        gs = OxmlElement("w:gridSpan")
        tcPr.append(gs)
    gs.set(qn("w:val"), str(span))


def set_width(tc, w):
    tcPr = tc.tcPr
    tcW = tcPr.find(qn("w:tcW"))
    if tcW is None:
        tcW = OxmlElement("w:tcW")
        tcPr.append(tcW)
    tcW.set(qn("w:type"), "dxa")
    tcW.set(qn("w:w"), str(w))


# ---------------------------------------------------------------- 记录表
def record_counts(content):
    """每类训练需要几行明细 = 本月该类活动数（最少 3 行，与模板一致）。"""
    plan = content.get("月计划", {})
    return [max(len(plan.get(c, [])), 3) for c in CATS]


def fit_record_table(tbl_el, weeks, counts=None):
    """记录表：日期列=排课节数，每类训练行数=该月活动数（至少 3）。"""
    counts = counts or [RECORD_ROW_PER_CAT] * len(CATS)
    trs = tr_of(tbl_el)
    for k in range(len(CATS) - 1, -1, -1):
        start = 2 + k * 3          # 模板每类固定 3 行，从最后一类往前改，前面行号不受影响
        need = counts[k]
        if need > 3:
            src = trs[start + 1]
            for _ in range(need - 3):
                trs[start + 2].addnext(copy.deepcopy(src))
        elif need < 3:
            for tr in trs[start + need:start + 3]:
                tbl_el.remove(tr)
    trs = tr_of(tbl_el)

    cols = grid_cols(tbl_el)
    first = tcs_of(trs[0])
    date_cell = first[-1]
    cur = len(cols) - 2

    if weeks < cur:
        for tr in trs:
            cells = tcs_of(tr)
            if len(cells) == 3:            # 表头合并行
                continue
            for tc in cells[2 + weeks:]:
                tr.remove(tc)
        for gc in cols[2 + weeks:]:
            tbl_el.tblGrid.remove(gc)
    elif weeks > cur:
        for _ in range(weeks - cur):
            for tr in trs:
                cells = tcs_of(tr)
                if len(cells) == 3:
                    continue
                cells[-1].addnext(copy.deepcopy(cells[-1]))
            tbl_el.tblGrid.append(copy.deepcopy(cols[-1]))

    set_span(date_cell, weeks)
    fixed = 801 + 2018
    dw = (RECORD_TOTAL_W - fixed) // weeks
    gc_all = grid_cols(tbl_el)
    for gc in gc_all[2:]:
        gc.set(qn("w:w"), str(dw))
    set_width(date_cell, dw * weeks)
    for tr in trs[1:]:
        cells = tcs_of(tr)
        for tc in cells[2:]:
            set_width(tc, dw)
    # 明细多（如每周 2 次课）时压缩行高，保证整表落在一页横向内
    hs = []
    for tr in trs:
        trPr = tr.find(qn("w:trPr"))
        th = trPr.find(qn("w:trHeight")) if trPr is not None else None
        hs.append(int(th.get(qn("w:val"))) if th is not None else 0)
    limit = 10000                       # twips，约 17.6cm，留出标题与表尾空间
    if sum(hs) > limit:
        head = sum(hs[:2]) or 600
        val = max(int((limit - head) / (len(trs) - 2)), 250)
        for tr in trs[2:]:
            trPr = tr.find(qn("w:trPr"))
            th = trPr.find(qn("w:trHeight")) if trPr is not None else None
            if th is not None:
                th.set(qn("w:val"), str(val))
                th.set(qn("w:hRule"), "atLeast")
    return trs


def fill_record_table(tbl_el, doc, content, weeks, dates):
    counts = record_counts(content)
    trs = tr_of(tbl_el)
    proto = None
    # 日期表头
    for i, d in enumerate(dates):
        set_p_text(cell_ps(tcs_of(trs[1])[2 + i])[0], d, proto)
    # 明细：每类最多 RECORD_ROW_PER_CAT 项
    plan = content.get("月计划", {})
    ratings = {}
    for wk in content.get("周", []):
        for ls in wk.get("教案", []):
            for k, v in (ls.get("记录评分") or {}).items():
                ratings.setdefault(k, {})[ls.get("日期", "")] = v
    for k, cat in enumerate(CATS):
        acts = plan.get(cat, [])[:counts[k]]
        for j, act in enumerate(acts):
            cells = tcs_of(trs[2 + k * counts[k] + j])
            set_p_text(cell_ps(cells[1])[0], act, proto)
            for i, d in enumerate(dates):
                v = ratings.get(act, {}).get(d, "") if act else ""
                set_p_text(cell_ps(cells[2 + i])[0], v, proto)
    # 效果评价
    effect = content.get("记录效果", {})
    eff_start = 2 + sum(counts)
    for j, label in enumerate(["满意", "较好", "一般"]):
        cells = tcs_of(trs[eff_start + j])
        set_p_text(cell_ps(cells[1])[0], label, proto)
        for i, mark in enumerate(list(effect.get(label, []))[:weeks]):
            set_p_text(cell_ps(cells[2 + i])[0], mark, proto)


# ---------------------------------------------------------------- 出勤表
def fit_att_table(tbl_el, days):
    trs = tr_of(tbl_el)
    cur = len(trs) - 4
    if days < cur:
        for tr in trs[4 + days:]:
            tbl_el.remove(tr)
    elif days > cur:
        for _ in range(days - cur):
            trs[-1].addnext(copy.deepcopy(trs[4]))
    # 压低日期行高，确保 34 行（含表头）不超过一页
    for tr in tr_of(tbl_el)[4:]:
        trPr = tr.find(qn("w:trPr"))
        if trPr is None:
            trPr = OxmlElement("w:trPr")
            tr.insert(0, trPr)
        th = trPr.find(qn("w:trHeight"))
        if th is not None:
            th.set(qn("w:val"), "380")     # 单位 twips（1/20 磅），≈0.67cm
            th.set(qn("w:hRule"), "atLeast")
    return tr_of(tbl_el)


def fill_att_table(tbl_el, content, days, month):
    trs = tr_of(tbl_el)
    name = content.get("儿童", {}).get("姓名", "")
    sex = content.get("儿童", {}).get("性别", "")
    # r1 月份
    cells = tcs_of(trs[1])
    set_p_text(cell_ps(cells[1])[0], "月 份", None)
    set_p_text(cell_ps(cells[2])[0], str(month), None)
    # r2 姓名/性别/出生年月
    set_p_text(cell_ps(tcs_of(trs[2])[0])[0],
               f" 姓名：{name}          性别：{sex}        出生年月：    ", None)
    # 日期
    sessions = {}
    if FILL_ATTENDANCE:
        for wk in content.get("周", []):
            for ls in wk.get("教案", []):
                d = ls.get("日期", "")
                try:
                    day = int(str(d).split(".")[-1])
                except ValueError:
                    continue
                sessions[day] = (ls.get("时间", wk.get("时间", "")),
                                 ls.get("康复内容", content.get("康复内容", "")))
    for i in range(days):
        cells = tcs_of(trs[4 + i])
        set_p_text(cell_ps(cells[0])[0], f"{month}月{i + 1}日", None)
        for tc in cells[1:]:
            set_p_text(cell_ps(tc)[0], "", None)
        if i + 1 in sessions:
            t, what = sessions[i + 1]
            set_p_text(cell_ps(cells[1])[0], t, None)
            set_p_text(cell_ps(cells[2])[0], content.get("康复人员", ""), None)
            set_p_text(cell_ps(cells[3])[0], what, None)


# ---------------------------------------------------------------- 主体
def cat_lines(plan, prefix_numbers=True, tail=False):
    out = []
    for i, cat in enumerate(CATS, 1):
        acts = plan.get(cat, [])
        head = f"{i}.{cat}：" if prefix_numbers else f"{cat}："
        out.append(head)
        out.append("、".join(acts) if acts else "")
    if tail:
        out.append("……")
    return out


def build(content, out_path, *, validate=False):
    doc = Document(str(SRC))
    body = doc.element.body
    kids = list(body.iterchildren())

    P_TITLE_M, T_M = kids[0], kids[2]
    P_TITLE_W, P_INFO_W, T_W = kids[6], kids[7], kids[8]
    P_TITLE_J, T_J = kids[9], kids[10]
    P_EMPTY = kids[3]
    SECT1_P, SECT2_P = kids[14], kids[22]
    P_TITLE_R, T_R, P_E_R, P_INFO_R, P_NOTE_R = kids[15], kids[16], kids[17], kids[18], kids[19]
    T_ATT, P_TAIL = kids[23], kids[24]
    SECT_FINAL = kids[25]

    proto_rpr = T_J.findall(qn("w:tr"))[0].findall(qn("w:tc"))[0] \
        .find(qn("w:p")).find(qn("w:r")).find(qn("w:rPr"))

    weeks = content.get("周", [])
    seq = []          # (角色, 元素)

    seq.append(("pm", clone(P_TITLE_M)))
    seq.append(("pe", clone(kids[1])))
    seq.append(("tm", clone(T_M)))
    for wi, wk in enumerate(weeks):
        seq.append(("pe", clone(P_EMPTY)))
        pw = clone(P_TITLE_W)
        page_break_before(pw)          # 强制分页：每周目标另起一页
        seq.append(("pw", pw))
        seq.append(("iw", clone(P_INFO_W)))
        seq.append(("tw", clone(T_W)))
        for ls in wk.get("教案", []):
            pj = clone(P_TITLE_J)
            page_break_before(pj)      # 强制分页：每份教案另起一页
            seq.append(("pj", pj))
            seq.append(("tj", clone(T_J)))
    seq.append(("s1", clone(SECT1_P)))
    seq.append(("pr", clone(P_TITLE_R)))
    seq.append(("tr", clone(T_R)))
    ir = clone(P_INFO_R)
    keep_next(ir)                     # 姓名行与备注行不拆开
    seq.append(("ir", ir))
    seq.append(("nr", clone(P_NOTE_R)))
    seq.append(("s2", clone(SECT2_P)))
    seq.append(("ta", clone(T_ATT)))
    seq.append(("pt", clone(P_TAIL)))   # 文末留一个 1pt 空段，避免 WPS 自动补段多出一页

    for ch in list(body.iterchildren()):
        body.remove(ch)
    for _, e in seq:
        body.append(e)
    body.append(SECT_FINAL)

    # ---- 月目标
    month = content.get("月份", "")
    child = dict(content.get("儿童", {}))
    if not str(child.get("年龄") or "").strip():
        auto_age = calc_age(child.get("姓名", ""), month, load_roster())
        if auto_age:
            child["年龄"] = auto_age
            print(f"名册命中：{child.get('姓名')} 按 {month} 计为 {auto_age} 岁")
    i_w = i_tw = i_j = 0
    for role, e in seq:
        if role == "tm":
            t = Table(e, doc)
            trs = t._tbl.findall(qn("w:tr"))
            c = tcs_of(trs[0])
            write_cell(c[2], child.get("姓名", ""), proto_rpr)
            write_cell(c[4], child.get("性别", ""), proto_rpr)
            write_cell(c[6], child.get("年龄", ""), proto_rpr)
            write_cell(tcs_of(trs[1])[1], "主要存在的问题：" + child.get("主要问题", ""), proto_rpr)
            plan_cell = tcs_of(trs[2])[1]
            ps = cell_ps(plan_cell)
            for i, cat in enumerate(CATS):
                # 首项段落自带自动编号（numPr），文字里不再重复写 1.
                label = f"{cat}：" if i == 0 else f"{i + 1}.{cat}："
                set_p_text(ps[i * 2], label, proto_rpr)
                acts = content.get("月计划", {}).get(cat, [])
                set_p_text(ps[i * 2 + 1], "、".join(acts), proto_rpr)
            if len(ps) > 6:
                set_p_text(ps[6], "", proto_rpr)
            # 制定计划日期
            c5 = tcs_of(trs[5])
            set_p_text(cell_ps(c5[-1])[0], month, proto_rpr)
        elif role == "tw":
            wk = weeks[i_tw]
            i_tw += 1
            t = Table(e, doc)
            trs = t._tbl.findall(qn("w:tr"))
            cell = tcs_of(trs[0])[1]
            ps = cell_ps(cell)
            for i, cat in enumerate(CATS):
                label = f"{cat}：" if i == 0 else f"{i + 1}.{cat}："
                set_p_text(ps[i * 2], label, proto_rpr)
                acts = wk.get("周目标", {}).get(cat, [])
                set_p_text(ps[i * 2 + 1], "、".join(acts), proto_rpr)
            if len(ps) > 6:
                set_p_text(ps[6], "", proto_rpr)
            done = wk.get("完成情况", [])
            cps = cell_ps(tcs_of(trs[1])[1])
            for i in range(len(cps)):
                set_p_text(cps[i], f"{i + 1}.{done[i]}" if i < len(done) and done[i] else "", proto_rpr)
        elif role == "iw":
            wk = weeks[i_w]
            i_w += 1
            date_txt = format_week_date(month, str(wk.get("日期", "")))
            set_p_text(e, f" 姓名：{child.get('姓名', '')}            年龄：{child.get('年龄') or '  '}岁"
                          f"            日期: {date_txt}", proto_rpr)
        elif role == "tj":
            flat = [ls for wk in weeks for ls in wk.get("教案", [])]
            ls = flat[i_j]
            i_j += 1
            t = Table(e, doc)
            trs = t._tbl.findall(qn("w:tr"))
            c0 = tcs_of(trs[0])
            write_cell(c0[0], "教学对象" if LABEL_LESSON else "姓名", proto_rpr)
            write_cell(c0[1], child.get("姓名", ""), proto_rpr)
            write_cell(c0[3], f"{content.get('康复人员', '')}（{content.get('场地', '')}）", proto_rpr)
            c1 = tcs_of(trs[1])
            write_cell(c1[0], "教学日期" if LABEL_LESSON else "日期", proto_rpr)
            write_cell(c1[1], ls.get("日期", ""), proto_rpr)
            write_cell(c1[3], ls.get("时间", ""), proto_rpr)
            goals = ls.get("教学目标", [])
            evals = ls.get("完成评价", [])
            for i in range(3):
                cells = tcs_of(trs[4 + i])
                write_cell(cells[1], goals[i] if i < len(goals) else "", proto_rpr)
                v = evals[i] if i < len(evals) else ""
                a, b, cc = VERDICTS.get(v, ("□", "□", "□"))
                write_cell(cells[2], f"独立完成{a} 辅助完成{b} 未完成{cc}", proto_rpr)
            write_cell(tcs_of(trs[7])[1], ls.get("教具", ""), proto_rpr)
            c8 = tcs_of(trs[8])
            write_cell(c8[1], ls.get("教法", "讲授、示范"), proto_rpr)
            write_cell(c8[3], ls.get("学法", "游戏、模仿"), proto_rpr)
            steps = ls.get("过程", [])
            lines = []
            for i, s in enumerate(steps, 1):
                lines.append(f"{i}.{s.get('名称', '')}")
                lines.append(s.get("描述", ""))
            write_cell(tcs_of(trs[10])[0], lines or [""], proto_rpr)
            boxes = []
            for k, q in (("现场沟通", "1、老师是否进行现场沟通指导？"),
                         ("参与教学", "2、家长是否参与教学活动，形成“老师-家长-孩子”共同参与的教学过程？")):
                v = ls.get("家长同训", {}).get(k, "")
                boxes.append(f"{q} 是{'√' if v == '是' else '□'}  否{'√' if v == '否' else '□'}")
            boxes.append("             家长签字：")
            write_cell(tcs_of(trs[11])[1], boxes, proto_rpr)
        elif role == "pr" and RECORD_TITLE:
            set_p_text(e, "康复训练记录（内容及评价）", proto_rpr)
        elif role == "ir":
            set_p_text(e, f"姓名： {child.get('姓名', '')}            年龄：  {child.get('年龄', '')} 岁"
                          f"                  日期： {month}                康复人员：{content.get('康复人员', '')}",
                       proto_rpr)
        elif role == "tr":
            dates = [ls.get("日期", "") for wk in weeks for ls in wk.get("教案", [])]
            counts = record_counts(content)
            fit_record_table(e, len(dates), counts)
            fill_record_table(e, doc, content, len(dates), dates)
        elif role == "ta":
            days = month_days(month)
            fit_att_table(e, days)
            fill_att_table(e, content, days, month_no(month))

    protect_tables(doc)
    shrink_sect_paragraphs(doc)
    destination = Path(out_path)
    destination.parent.mkdir(parents=True, exist_ok=True)
    if validate:
        # 先重读已保存的文件。校验失败时保留同路径上的原有教案。
        with tempfile.NamedTemporaryFile(dir=destination.parent, suffix=".docx", delete=False) as saved:
            temporary = Path(saved.name)
        try:
            doc.save(str(temporary))
            validate_blank_plan(Document(str(temporary)), content, child)
            temporary.replace(destination)
        finally:
            temporary.unlink(missing_ok=True)
    else:
        doc.save(str(destination))
    return out_path


def expect_text(actual, expected, field):
    if actual.strip() != str(expected).strip():
        if expected == "":
            raise ValueError(f"输出校验失败：{field}应留空。")
        raise ValueError(f"输出校验失败：{field}与预期不符。")


def expect_table(table, rows, columns, name):
    shape = (len(table.rows), len(table.columns))
    if shape != (rows, columns):
        raise ValueError(f"输出校验失败：{name}应为 {rows} 行 × {columns} 列，实际为 {shape[0]} 行 × {shape[1]} 列。")
    for i, row in enumerate(table.rows, 1):
        if len(row.cells) != columns:
            raise ValueError(f"输出校验失败：{name}第 {i} 行的合并单元格与列数不符。")


def paragraph_text(element, doc, field):
    if element is None or element.tag != qn("w:p"):
        raise ValueError(f"输出校验失败：缺少{field}。")
    return Paragraph(element, doc).text


def validate_blank_plan(doc, content, child):
    """校验排课入口生成的课前教案。已有记录 JSON 可保留人工填写内容。"""
    weeks = content["周"]
    lessons = [lesson for week in weeks for lesson in week["教案"]]
    tables = doc.tables
    expected_count = 3 + len(weeks) + len(lessons)
    if len(tables) != expected_count:
        raise ValueError(f"输出校验失败：应有 {expected_count} 张表（{len(weeks)} 张周计划、"
                         f"{len(lessons)} 张日教案及 3 张固定表），实际为 {len(tables)} 张。")

    sections = doc.sections
    expected_sections = [(210, 297, WD_ORIENT.PORTRAIT), (297, 210, WD_ORIENT.LANDSCAPE),
                         (210, 297, WD_ORIENT.PORTRAIT)]
    if len(sections) != len(expected_sections):
        raise ValueError("输出校验失败：文档应有纵向、横向、纵向三个分节。")
    for i, (section, expected) in enumerate(zip(sections, expected_sections), 1):
        size = tuple(round(length.mm) if length is not None else None
                     for length in (section.page_width, section.page_height))
        if (*size, section.orientation) != expected:
            orientation = "横向" if expected[2] == WD_ORIENT.LANDSCAPE else "纵向"
            raise ValueError(f"输出校验失败：第 {i} 节应为 A4 {orientation}。")

    month = content["月份"]
    name, age = child["姓名"], child.get("年龄", "")
    month_table = tables[0]
    expect_table(month_table, 7, 9, "月目标表")
    expect_text(month_table.cell(0, 2).text, name, "月目标表姓名")
    expect_text(month_table.cell(0, 8).text, age, "月目标表年龄")
    expect_text(month_table.cell(5, 6).text, month, "月目标表计划月份")
    expect_text(month_table.cell(5, 1).text, "", "月目标表家长签名")
    expect_text(month_table.cell(6, 1).text, "", "月目标表康复人员签字")

    table_index = 1
    for week_index, week in enumerate(weeks, 1):
        table = tables[table_index]
        label = f"第 {week_index} 张周计划"
        expect_table(table, 4, 2, label)
        info = paragraph_text(table._tbl.getprevious(), doc, f"{label}的基本信息")
        fields = re.fullmatch(r"\s*姓名：(.*?)\s+年龄：(.*?)岁\s+日期:\s*(.*?)\s*", info)
        if not fields:
            raise ValueError(f"输出校验失败：{label}缺少姓名、年龄或周日期信息。")
        week_date = format_week_date(month, week["日期"])
        for actual, expected, field in zip(fields.groups(), (name, age, week_date), ("姓名", "年龄", "周日期")):
            expect_text(actual, expected, f"{label}{field}")
        for row, field in enumerate(("完成情况", "家长签字", "康复人员签字"), 1):
            expect_text(table.cell(row, 1).text, "", f"{label}{field}")
        table_index += 1
        for lesson_index, lesson in enumerate(week["教案"], 1):
            validate_lesson_table(tables[table_index], lesson, name, f"第 {week_index} 份周计划的第 {lesson_index} 张日教案")
            table_index += 1

    validate_record_table(doc, tables[-2], content, lessons, name, age, month)
    validate_attendance_table(tables[-1], month, child)


def validate_record_table(doc, record, content, lessons, name, age, month):
    detail_count = sum(record_counts(content))
    expect_table(record, 2 + detail_count + 3, 2 + len(lessons), "训练记录表")
    for column, (cell, lesson) in enumerate(zip(record.rows[1].cells[2:], lessons), 1):
        expect_text(cell.text, lesson["日期"], f"训练记录表第 {column} 节课的日期")
    for row_index, row in enumerate(record.rows[2:], 3):
        field = "评分" if row_index <= 2 + detail_count else "训练效果"
        for column, cell in enumerate(row.cells[2:], 1):
            expect_text(cell.text, "", f"训练记录表第 {row_index} 行第 {column} 节课的{field}")
    info_element = record._tbl.getnext()
    info = paragraph_text(info_element, doc, "训练记录表的基本信息")
    fields = re.fullmatch(r"\s*姓名：\s*(.*?)\s+年龄：\s*(.*?)\s*岁\s+日期：\s*(.*?)\s+康复人员：\s*(.*?)\s*", info)
    if not fields:
        raise ValueError("输出校验失败：训练记录表缺少姓名、年龄、月份或康复人员信息。")
    for actual, expected, field in zip(fields.groups(), (name, age, month, content["康复人员"]),
                                       ("姓名", "年龄", "月份", "康复人员")):
        expect_text(actual, expected, f"训练记录表{field}")
    note = paragraph_text(info_element.getnext(), doc, "训练记录表的备注和家长签字栏")
    _, signature_label, signature = note.rpartition("家长签字：")
    if not signature_label:
        raise ValueError("输出校验失败：训练记录表缺少家长签字栏。")
    expect_text(signature, "", "训练记录表家长签字")


def validate_attendance_table(attendance, month, child):
    days, number = month_days(month), month_no(month)
    expect_table(attendance, 4 + days, 5, "出勤表")
    expect_text(attendance.cell(1, 4).text, number, "出勤表月份")
    fields = re.fullmatch(r"\s*姓名：(.*?)\s+性别：(.*?)\s+出生年月：(.*?)\s*", attendance.cell(2, 0).text)
    if not fields:
        raise ValueError("输出校验失败：出勤表缺少姓名、性别或出生年月栏。")
    expect_text(fields[1], child["姓名"], "出勤表姓名")
    expect_text(fields[2], child.get("性别", ""), "出勤表性别")
    expect_text(fields[3], "", "出勤表出生年月")
    for day, row in enumerate(attendance.rows[4:], 1):
        label = f"出勤表 {number} 月 {day} 日"
        expect_text(row.cells[0].text, f"{number}月{day}日", f"{label}的日期")
        for cell, field in zip(row.cells[1:], ("康复时间", "康复人员", "康复内容", "备注")):
            expect_text(cell.text, "", f"{label}的{field}")


def validate_lesson_table(table, lesson, name, label):
    expect_table(table, 12, 6, label)
    expect_text(table.cell(0, 1).text, name, f"{label}姓名")
    expect_text(table.cell(1, 1).text, lesson["日期"], f"{label}日期")
    expect_text(table.cell(1, 5).text, lesson["时间"], f"{label}时间")
    for row, cat in enumerate(CATS, 4):
        expect_text(table.cell(row, 4).text, "独立完成□ 辅助完成□ 未完成□", f"{label}的{cat}完成情况")
    participation = table.cell(11, 1).text.splitlines()
    if len(participation) != 3:
        raise ValueError(f"输出校验失败：{label}的家长同训栏应包含两项勾选和家长签字栏。")
    for i, line in enumerate(participation[:2], 1):
        if not re.fullmatch(r".*？\s*是□\s+否□\s*", line):
            raise ValueError(f"输出校验失败：{label}的家长同训第 {i} 项应保留空白勾选框。")
    expect_text(participation[2], "家长签字：", f"{label}家长签字栏")


def month_no(month_str):
    digits = "".join(ch if ch.isdigit() else " " for ch in str(month_str)).split()
    return int(digits[1]) if len(digits) > 1 else (int(digits[0]) if digits else 1)


def month_days(month_str):
    digits = "".join(ch if ch.isdigit() else " " for ch in str(month_str)).split()
    if len(digits) < 2:
        return 30
    return calendar.monthrange(int(digits[0]), int(digits[1]))[1]


def format_week_date(month, value):
    try:
        date = datetime.date.fromisoformat(value)
    except ValueError:
        # 旧 JSON 入口的周日期仍支持 M.D。
        try:
            mm, dd = [int(x) for x in value.split(".")[:2]]
            year = "".join(c for c in str(month) if c.isdigit())[:4]
            return f"{year}年{mm}月{dd}日"
        except ValueError:
            return f"{month}{value}日"
    return f"{date.year}年{date.month}月{date.day}日"


def parse_month(month):
    month_parts = re.fullmatch(r"([0-9]{4})\s*(?:年\s*([0-9]{1,2})\s*月|[-/]([0-9]{1,2}))",
                               month.strip())
    if not month_parts:
        raise ValueError(f"计划月份「{month}」格式不正确，请使用 YYYY年M月。")
    year = int(month_parts[1])
    number = int(month_parts[2] or month_parts[3])
    if year < 1 or not 1 <= number <= 12:
        raise ValueError(f"计划月份「{month}」不是有效的年月。")
    return year, number


def parse_lesson_date(year, month, raw_date):
    parts = re.fullmatch(r"([0-9]{1,2})\.([0-9]{1,2})", raw_date.strip())
    if not parts:
        raise ValueError(f"上课日期「{raw_date}」格式不正确，请使用 M.D（如 11.4）。")
    if int(parts[1]) != month:
        raise ValueError(f"上课日期「{raw_date}」不在计划月份 {year}年{month}月内。")
    try:
        return datetime.date(year, month, int(parts[2]))
    except ValueError as exc:
        raise ValueError(f"{year}年{month}月没有「{raw_date}」这一天。") from exc


def date_label(date):
    return f"{date.month}.{date.day}"


def parse_lesson_time(raw_date, raw_time):
    time_text = raw_time.strip()
    parts = re.fullmatch(r"([0-9]{1,2}):([0-9]{2})\s*[-–—]\s*([0-9]{1,2}):([0-9]{2})", time_text)
    try:
        if not parts:
            raise ValueError
        start_hour, start_minute, end_hour, end_minute = map(int, parts.groups())
        start = datetime.time(start_hour, start_minute)
        end = datetime.time(end_hour, end_minute)
    except ValueError as exc:
        raise ValueError(f"「{raw_date}」的上课时间「{raw_time}」无效，请使用 24 小时制，如 9:00-10:00。") from exc
    if end <= start:
        raise ValueError(f"「{raw_date}」的上课时间「{raw_time}」结束时间必须晚于开始时间。")
    return start, time_text


def parse_schedule(month, dates, time, times):
    year, number = parse_month(month)
    if not dates:
        raise ValueError("请提供至少一个上课日期。")
    if times is not None and len(times) != len(dates):
        raise ValueError(f"逐节时间有 {len(times)} 项，上课日期有 {len(dates)} 项，两者数量必须一致。")

    schedule = []
    for raw_date, raw_time in zip(dates, times if times is not None else [time] * len(dates)):
        date = parse_lesson_date(year, number, raw_date)
        start, time_text = parse_lesson_time(raw_date, raw_time)
        schedule.append((date, start, time_text))
    schedule.sort(key=lambda session: (session[0], session[1]))
    return schedule


def activity_snapshot(activity, label):
    if not isinstance(activity, dict):
        raise ValueError(f"{label}必须是 JSON 对象。")
    snapshot = {}
    for field in ("名称", "描述", "教具"):
        value = activity.get(field)
        if not isinstance(value, str) or (field != "教具" and not value.strip()):
            raise ValueError(f"{label}的「{field}」无效。名称和描述需为非空文字，无教具时填空字符串。")
        snapshot[field] = value
    return snapshot


def load_lib():
    try:
        data = json.loads(LIB.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        raise ValueError(f"活动库 {LIB} 的 JSON 格式错误（第 {exc.lineno} 行，第 {exc.colno} 列）。") from exc
    except (OSError, UnicodeError) as exc:
        raise ValueError(f"无法读取活动库 {LIB}：{exc}") from exc
    if not isinstance(data, dict):
        raise ValueError(f"活动库 {LIB} 的顶层必须是 JSON 对象。")

    for cat in CATS:
        pool = data.get(cat, [])
        if not isinstance(pool, list):
            raise ValueError(f"活动库「{cat}」必须是列表。")
        names = set()
        for index, activity in enumerate(pool, 1):
            label = f"活动库「{cat}」第 {index} 项"
            name = activity_snapshot(activity, label)["名称"].strip()
            if name in names:
                raise ValueError(f"{label}的名称「{name}」在该类别中重复。")
            names.add(name)
    return {cat: data.get(cat, []) for cat in CATS}


def pick_activities(lib, count, allow_repeat):
    shortages = []
    for cat, pool in lib.items():
        size = len(pool)
        if not size or (size < count and not allow_repeat):
            shortages.append(f"{cat}有 {size} 项，需要 {count} 项，还缺 {count - size} 项")
    if shortages:
        hint = "请补充活动库。"
        if all(lib.values()):
            hint = "请补充活动库，或在确认允许复用后加 --allow-repeat。"
        raise ValueError(f"活动库不足：{'；'.join(shortages)}。{hint}")

    picks = {}
    for cat, pool in lib.items():
        selected = random.sample(pool, min(count, len(pool)))
        if len(selected) < count:
            selected.extend(random.choices(pool, k=count - len(selected)))
        picks[cat] = selected
    return picks


def auto_content(name, month, dates, time="9:00-10:00", teacher="", site="", times=None, *, allow_repeat=False):
    """校验排课后，每类独立随机选取活动。"""
    return content_from_plan(new_plan(name, month, dates, time, teacher, site, times, allow_repeat=allow_repeat))


def new_plan(name, month, dates, time, teacher, site, times, *, allow_repeat):
    if not name.strip():
        raise ValueError("请提供孩子姓名。")
    schedule = parse_schedule(month, dates, time, times)
    picks = pick_activities(load_lib(), len(schedule), allow_repeat)
    return {
        "版本": PLAN_VERSION,
        "姓名": name,
        "月份": month,
        "康复人员": teacher or "殷素素",
        "场地": site or "感统室01",
        "课次": [{
            "日期": date_label(date),
            "时间": time_text,
            "活动": {cat: picks[cat][i] for cat in CATS},
        } for i, (date, _, time_text) in enumerate(schedule)],
    }


def content_from_plan(plan):
    appointments = plan["课次"]
    year, month = parse_month(plan["月份"])
    lessons, by_week = [], []
    for i, appointment in enumerate(appointments):
        date = parse_lesson_date(year, month, appointment["日期"])
        items = [appointment["活动"][cat] for cat in CATS]
        tools = []
        for it in items:
            for t in map(str.strip, it["教具"].split("、")):
                if t and t not in tools:
                    tools.append(t)
        lessons.append({
            "日期": appointment["日期"],
            "时间": appointment["时间"],
            "教学目标": [it["名称"] for it in items],
            "完成评价": ["", "", ""],
            "教具": "、".join(tools),
            "教法": "讲授、示范",
            "学法": "游戏、模仿",
            "过程": [{"名称": it["名称"], "描述": it["描述"]} for it in items],
            "家长同训": {"现场沟通": "", "参与教学": ""},
            "记录评分": {},
        })
        mon = date - datetime.timedelta(days=date.weekday())
        if by_week and by_week[-1][0] == mon:
            by_week[-1][1].append(i)
        else:
            by_week.append((mon, [i]))
    # 仅当两个自然周连续且各有一节课时，合并为一份周计划。
    groups, k = [], 0
    while k < len(by_week):
        mon, idx = by_week[k]
        k += 1
        if len(idx) == 1 and k < len(by_week):
            next_mon, next_idx = by_week[k]
            if len(next_idx) == 1 and (next_mon - mon).days == 7:
                idx = idx + next_idx
                k += 1
        groups.append((mon, idx))
    weeks = [{
        "日期": mon.isoformat(),
        "时间": lessons[idx[0]]["时间"],
        "周目标": {cat: [appointments[i]["活动"][cat]["名称"] for i in idx] for cat in CATS},
        "完成情况": ["", "", ""],
        "教案": [lessons[i] for i in idx],
    } for mon, idx in groups]
    return {
        "儿童": {"姓名": plan["姓名"], "性别": "", "年龄": "",
                 "主要问题": "感觉统合，生活自理能力，社会适应能力"},
        "月份": plan["月份"],
        "康复人员": plan["康复人员"],
        "场地": plan["场地"],
        "康复内容": "感觉统合训练",
        "月计划": {cat: [appointment["活动"][cat]["名称"] for appointment in appointments] for cat in CATS},
        "周": weeks,
        "记录效果": {"满意": [], "较好": [], "一般": []},
    }


def validate_saved_plan(plan):
    if not isinstance(plan, dict) or type(plan.get("版本")) is not int or plan["版本"] != PLAN_VERSION:
        raise ValueError(f"无法识别计划文件。请使用首次生成时保存的版本 {PLAN_VERSION} 计划。")
    validated = {"版本": PLAN_VERSION}
    for key in ("姓名", "月份", "康复人员", "场地"):
        value = plan.get(key)
        if not isinstance(value, str) or not value.strip():
            raise ValueError(f"计划文件的「{key}」须为非空文字。")
        validated[key] = value
    year, month = parse_month(validated["月份"])
    appointments = plan.get("课次")
    if not isinstance(appointments, list) or not appointments:
        raise ValueError("计划文件须有至少一节课。")
    slots = {}
    for i, appointment in enumerate(appointments, 1):
        if not isinstance(appointment, dict):
            raise ValueError(f"计划文件第 {i} 节课须为 JSON 对象。")
        raw_date, raw_time = appointment.get("日期"), appointment.get("时间")
        if not isinstance(raw_date, str) or not isinstance(raw_time, str):
            raise ValueError(f"计划文件第 {i} 节课缺少日期或时间。")
        date = parse_lesson_date(year, month, raw_date)
        if date in slots:
            raise ValueError(f"「{raw_date}」已有一节课。局部重出的计划按每天一节保存。")
        _, time_text = parse_lesson_time(raw_date, raw_time)
        activities = appointment.get("活动")
        if not isinstance(activities, dict) or set(activities) != set(CATS):
            raise ValueError(f"计划文件「{raw_date}」的活动须覆盖三类训练。")
        slots[date] = {
            "日期": date_label(date),
            "时间": time_text,
            "活动": {cat: activity_snapshot(activities[cat], f"计划文件「{raw_date}」的{cat}")
                   for cat in CATS},
        }
    validated["课次"] = [slots[date] for date in sorted(slots)]
    return validated


def select_edit_activity(pool, appointments, category, date, allow_repeat, current=None, name=None):
    candidates = pool
    if name is not None:
        candidates = [activity for activity in candidates if activity["名称"].strip() == name]
        if not candidates:
            raise ValueError(f"「{date}」的{category}活动库中找不到「{name}」。")
    used = {appointment["活动"][category]["名称"].strip() for appointment in appointments}
    alternatives = [activity for activity in candidates if activity["名称"].strip() != current]
    unused = [activity for activity in alternatives if activity["名称"].strip() not in used]
    choices = unused or (alternatives if allow_repeat else [])
    if not choices:
        hint = "经确认允许复用后可加 --allow-repeat。" if alternatives else "请补充该类活动库或更换活动名称。"
        raise ValueError(f"「{date}」没有可选的{category}活动。{hint}")
    return random.choice(choices)


def edit_parts(value, flag, maxsplit=1):
    parts = [part.strip() for part in value.split("=", maxsplit)]
    if len(parts) < 2 or not all(parts):
        raise ValueError(f"{flag} 的值「{value}」有误，请用等号连接日期和修改内容。")
    return parts


def revise_plan(plan, options):
    year, month = parse_month(plan["月份"])
    appointments = {lesson["日期"]: {**lesson, "活动": dict(lesson["活动"])} for lesson in plan["课次"]}
    for value in options.set_time:
        raw_date, raw_time = edit_parts(value, "--set-time")
        date = date_label(parse_lesson_date(year, month, raw_date))
        if date not in appointments:
            raise ValueError(f"计划中没有「{date}」这节课。")
        _, appointments[date]["时间"] = parse_lesson_time(date, raw_time)

    library = load_lib() if options.replace_activity or options.add_lesson else {}
    # 先应用替换，补课时将修订后已有的活动排除在默认候选之外。
    for value in options.replace_activity:
        raw_date, category, *names = edit_parts(value, "--replace-activity", maxsplit=2)
        date = date_label(parse_lesson_date(year, month, raw_date))
        if date not in appointments:
            raise ValueError(f"计划中没有「{date}」这节课。")
        if category not in CATS:
            raise ValueError(f"活动类别「{category}」无效，请使用：{'、'.join(CATS)}。")
        activity = appointments[date]["活动"][category]
        appointments[date]["活动"][category] = select_edit_activity(
            library[category], appointments.values(), category, date, options.allow_repeat,
            current=activity["名称"].strip(), name=names[0] if names else None,
        )

    for value in options.add_lesson:
        raw_date, raw_time = edit_parts(value, "--add-lesson")
        date = date_label(parse_lesson_date(year, month, raw_date))
        if date in appointments:
            raise ValueError(f"「{date}」已有一节课。改动课时请使用 --set-time。")
        _, time_text = parse_lesson_time(date, raw_time)
        activities = {
            category: select_edit_activity(library[category], appointments.values(), category, date,
                                           options.allow_repeat)
            for category in CATS
        }
        appointments[date] = {"日期": date, "时间": time_text, "活动": activities}
    return {**plan, "课次": list(appointments.values())}


def export_plan(plan, out, plan_out=None, source=None):
    if plan_out is None:
        build(content_from_plan(plan), out, validate=True)
        return
    if source is not None and source.resolve() in (out.resolve(), plan_out.resolve()):
        raise ValueError("修订输出不能覆盖原计划，请使用其他文件名。")
    if plan_out.resolve() == out.resolve():
        raise ValueError("Word 输出和计划文件须使用不同路径。")
    if plan_out.is_dir():
        raise ValueError(f"计划输出路径是目录：{plan_out}")
    plan = validate_saved_plan(plan)
    plan_out.parent.mkdir(parents=True, exist_ok=True)
    saved = None
    try:
        with tempfile.NamedTemporaryFile(mode="w", encoding="utf-8", dir=plan_out.parent, delete=False) as stream:
            saved = Path(stream.name)
            json.dump(plan, stream, ensure_ascii=False, indent=2)
            stream.write("\n")
        build(content_from_plan(plan), out, validate=True)
        try:
            saved.replace(plan_out)
        except OSError as exc:
            raise ValueError(f"Word 已保存到「{out}」，但无法发布计划文件「{plan_out}」：{exc}") from exc
    finally:
        if saved is not None:
            saved.unlink(missing_ok=True)


def run_revision(args):
    parser = argparse.ArgumentParser(description="从本地计划局部重出教案。", prog="generate.py revise")
    parser.add_argument("plan", type=Path, help="已有的计划文件")
    parser.add_argument("--out", required=True, type=Path, help="修订版 Word 路径")
    parser.add_argument("--save-plan", type=Path, help="新计划文件路径，默认保存为同名 .plan.json")
    parser.add_argument("--set-time", action="append", default=[], metavar="日期=时间", help="修改既有课次的时间")
    parser.add_argument("--add-lesson", action="append", default=[], metavar="日期=时间", help="新增一节课")
    parser.add_argument("--replace-activity", action="append", default=[], metavar="日期=类别[=名称]",
                        help="替换指定类别的活动，可指定活动库中的名称")
    parser.add_argument("--allow-repeat", action="store_true", help="允许复用同月已有的同类活动")
    options = parser.parse_args(args)
    try:
        plan_out = options.save_plan or options.out.with_suffix(".plan.json")
        source = validate_saved_plan(json.loads(options.plan.read_text(encoding="utf-8")))
        revised = revise_plan(source, options)
        export_plan(revised, options.out, plan_out, options.plan)
    except (ValueError, OSError) as exc:
        parser.error(str(exc))
    print("已生成：", options.out)
    print("已保存计划：", plan_out)


def main():
    args = sys.argv[1:]
    if args and args[0] == "revise":
        run_revision(args[1:])
        return
    if args and not args[0].startswith("-"):
        parser = argparse.ArgumentParser(description="按已有内容 JSON 生成感统教案。")
        parser.add_argument("content_json", type=Path)
        parser.add_argument("output_docx", type=Path)
        options = parser.parse_args(args)
        content = json.loads(options.content_json.read_text(encoding="utf-8"))
        out = build(content, options.output_docx)
        print(f"已生成：{out}")
        return

    parser = argparse.ArgumentParser(
        description="按排课生成小海星感统训练教案。",
        epilog="局部重出请运行 generate.py revise --help。已有内容 JSON 仍可用 内容.json 输出.docx 生成。",
    )
    parser.add_argument("--name", required=True, type=str.strip, help="孩子姓名")
    parser.add_argument("--month", required=True, type=str.strip, help="计划月份，如 2026年11月")
    parser.add_argument("--dates", required=True, help="逗号分隔的上课日期，如 11.4,11.11")
    time_args = parser.add_mutually_exclusive_group(required=True)
    time_args.add_argument("--time", help="所有课次的统一时间，如 9:00-10:00")
    time_args.add_argument("--times", help="逗号分隔的逐节时间，按输入日期的顺序填写")
    parser.add_argument("--teacher", default="", type=str.strip, help="康复人员，默认殷素素")
    parser.add_argument("--site", default="", type=str.strip, help="场地，默认感统室01")
    parser.add_argument("--out", type=Path, help="DOCX 输出路径，默认保存到输出目录")
    parser.add_argument("--save-plan", type=Path, help="另外保存用于局部重出的本地 .plan.json")
    parser.add_argument("--allow-repeat", action="store_true", help="活动不足时允许复用已有活动")
    options = parser.parse_args(args)
    dates = re.split(r"[,，]", options.dates) if options.dates.strip() else []
    times = re.split(r"[,，]", options.times) if options.times is not None else None
    filename = re.sub(r'[<>:"/\\|?*]', "-", f"{options.name}_{options.month}_感统教案.docx")
    out = options.out or Path("输出") / filename
    try:
        plan = new_plan(options.name, options.month, dates, options.time,
                        options.teacher, options.site, times, allow_repeat=options.allow_repeat)
        export_plan(plan, out, options.save_plan)
    except (ValueError, OSError) as exc:
        parser.error(str(exc))
    print("已生成：", out)
    if options.save_plan:
        print("已保存计划：", options.save_plan)
    print("本次抽到的活动：")
    for cat in CATS:
        print("  ", cat, "→", "、".join(lesson["活动"][cat]["名称"] for lesson in plan["课次"]))


if __name__ == "__main__":
    main()
