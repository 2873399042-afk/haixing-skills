#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
小海星感统教案自动生成器
=========================
用法：
    python3 教案生成器/generate.py 教案生成器/示例内容.json 输出.docx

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
import calendar
import copy
import datetime
import json
import os
import random
import re
import sys
from pathlib import Path

from docx import Document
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


def build(content, out_path):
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
            md = str(wk.get("日期", ""))
            try:
                mm, dd = [int(x) for x in md.split(".")[:2]]
                year = "".join(c for c in str(month) if c.isdigit())[:4]
                date_txt = f"{year}年{mm}月{dd}日"
            except (ValueError, IndexError):
                date_txt = f"{month}{md}日"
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
    doc.save(str(out_path))
    return out_path


def month_no(month_str):
    digits = "".join(ch if ch.isdigit() else " " for ch in str(month_str)).split()
    return int(digits[1]) if len(digits) > 1 else (int(digits[0]) if digits else 1)


def month_days(month_str):
    digits = "".join(ch if ch.isdigit() else " " for ch in str(month_str)).split()
    if len(digits) < 2:
        return 30
    return calendar.monthrange(int(digits[0]), int(digits[1]))[1]


def load_lib():
    try:
        data = json.loads(LIB.read_text(encoding="utf-8"))
    except (FileNotFoundError, json.JSONDecodeError):
        return {}
    return {c: [x for x in data.get(c, []) if isinstance(x, dict)] for c in CATS}


def week_monday(month, md):
    """把 11.4 换算成该周周一的 11.2 写法。"""
    try:
        y, m = [int(x) for x in re.findall(r"\d+", str(month))[:2]]
        d = int(str(md).split(".")[-1])
        dt = datetime.date(y, m, d)
        mon = dt - datetime.timedelta(days=dt.weekday())
        return f"{mon.month}.{mon.day}"
    except (ValueError, IndexError):
        return md


def auto_content(name, month, dates, time="9:00-10:00", teacher="", site="", times=None):
    """从活动库全随机抽题：每次生成都不一样，同一孩子也不固定。"""
    lib = load_lib()
    times = times or []
    n = len(dates)
    picks = {}
    for cat in CATS:
        pool = lib.get(cat) or []
        if not pool:
            picks[cat] = []
            continue
        if n <= len(pool):
            picks[cat] = random.sample(pool, n)
        else:
            picks[cat] = [random.choice(pool) for _ in range(n)]
    # 每 2 份日计划配 1 张周目标表：一周 1 次课时＝两周合并成一份周计划 + 两份日计划
    lessons, act_of = [], []
    for i, d in enumerate(dates):
        items = [picks[c][i] for c in CATS if picks[c]]
        tools = []
        for it in items:
            for t in str(it.get("教具", "")).split("、"):
                if t and t not in tools:
                    tools.append(t)
        lessons.append({
            "日期": d,
            "时间": times[i] if i < len(times) and times[i] else time,
            "教学目标": [it["名称"] for it in items],
            "完成评价": ["", "", ""],
            "教具": "、".join(tools),
            "教法": "讲授、示范",
            "学法": "游戏、模仿",
            "过程": [{"名称": it["名称"], "描述": it.get("描述", "")} for it in items],
            "家长同训": {"现场沟通": "", "参与教学": ""},
            "记录评分": {},
        })
        act_of.append({c: picks[c][i]["名称"] for c in CATS if picks[c]})
    # 周计划口径：默认一周一份；仅当「连续两周各只有 1 节课」时合并成 1 份周计划 + 2 份日计划
    by_week = []
    for i, d in enumerate(dates):
        mon = week_monday(month, d)
        if by_week and by_week[-1][0] == mon:
            by_week[-1][1].append(i)
        else:
            by_week.append([mon, [i]])
    groups, k = [], 0
    while k < len(by_week):
        mon, idx = by_week[k]
        if len(idx) == 1 and k + 1 < len(by_week) and len(by_week[k + 1][1]) == 1:
            groups.append((mon, idx + by_week[k + 1][1]))
            k += 2
        else:
            groups.append((mon, idx))
            k += 1
    weeks = [{
        "日期": mon,
        "时间": times[idx[0]] if idx[0] < len(times) and times[idx[0]] else time,
        "周目标": {c: [act_of[i][c] for i in idx] for c in CATS if picks[c]},
        "完成情况": ["", "", ""],
        "教案": [lessons[i] for i in idx],
    } for mon, idx in groups]
    return {
        "儿童": {"姓名": name, "性别": "", "年龄": "",
                 "主要问题": "感觉统合，生活自理能力，社会适应能力"},
        "月份": month,
        "康复人员": teacher or "殷素素",
        "场地": site or "感统室01",
        "康复内容": "感觉统合训练",
        "月计划": {c: [p["名称"] for p in picks[c]] for c in CATS if picks[c]},
        "周": weeks,
        "记录效果": {"满意": [], "较好": [], "一般": []},
    }


def main():
    args = sys.argv[1:]
    if "--name" in args:
        def opt(k, default=""):
            return args[args.index(k) + 1] if k in args else default

        name = opt("--name")
        month = opt("--month")
        dates = [x.strip() for x in opt("--dates").split(",") if x.strip()]
        times = [x.strip() for x in opt("--times").split(",") if x.strip()]
        out = opt("--out") or f"输出/{name}_{month}_感统教案.docx"
        content = auto_content(name, month, dates, opt("--time", "9:00-10:00"),
                               opt("--teacher"), opt("--site"), times)
        build(content, out)
        print("已生成：", out)
        print("本次抽到的活动：")
        for cat in CATS:
            print("  ", cat, "→", "、".join(content["月计划"].get(cat, [])))
        return

    if len(args) < 2:
        print(__doc__)
        sys.exit(1)
    content = json.loads(Path(args[0]).read_text(encoding="utf-8"))
    out = build(content, args[1])
    print(f"已生成：{out}")


if __name__ == "__main__":
    main()
