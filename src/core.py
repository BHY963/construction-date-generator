# -*- coding: utf-8 -*-
"""日期排期内核：读工序清单 → 按分部起始日期与逻辑顺序铺日期 → 写资料日期台账。

约定：
  · 清单里同一分部表的行序＝施工顺序（程序按行序推进，并自动校正逻辑依赖）；
  · 排期结果按「模板行号」定位，同名检验批不会写错行；
  · 模板行留空＝追加模板里没有的节点（如地基验槽、主体验收）。
"""
import datetime as dt
import io
import os
import re
from copy import copy

import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.views import Selection

from defaults import (ACCEPT_WORDS, ALIAS_KEYS, ALIAS_TOKENS, AUTO_JOIN_BEFORE,
                      BASEMENT_POOL_MAX,
                      DEFAULT_DAYS, DEFAULT_DAYS_FALLBACK, DEFAULT_SEGMENTS,
                      DEFAULT_SEGMENT_FALLBACK, DEPENDENCIES, DIV_ORDER, DIV_SHEETS,
                      FACADE_PARTS, FACADE_WORDS, FOLLOW, FOLLOW_OF, NO_REBAR_WORDS,
                      PART_SCOPE, POUR_ANCHOR_SKIP, PRESET, PRE_POUR_GAP, PRE_POUR_REPORT,
                      ROLL_DEFAULT_YES, SCOPE_FALLBACK, SEG_FIXED_ORDER, SEG_LABELS,
                      SEG_NO_WORK, SEG_POOL_MAX, SEG_STEP, SEG_WORK_ALIASES)

NAME_LIMIT = 22          # 台账 D 列超 22 字，施工日记当天折第二页
DAY_ITEM_LIMIT = 7       # 日志生成器每天最多写 7 条
MAX_GAP = 30             # 相邻节点空档上限，第一步会当停工跳过
DEFAULT_PITCH = 7        # 没填结束日期时的默认节拍：一层 7 天
DATE_RE = re.compile(r"^(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})日?$")
YES = ("是", "Y", "y", "1", "TRUE", "true", "True")


def parse_date(text):
    if text is None or text == "":
        return None
    if isinstance(text, dt.datetime):
        return text.date()
    if isinstance(text, dt.date):
        return text
    m = DATE_RE.match(str(text).strip())
    if not m:
        raise ValueError("日期格式应为 2024-05-20 或 2024年5月20日：%s" % text)
    return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))


def parse_span(text):
    """起始日期一格可写 2024-05-20 或 2024-05-20~2024-09-30，返回 (开始, 结束或 None)。"""
    if text is None or str(text).strip() == "":
        return None, None
    if isinstance(text, (dt.date, dt.datetime)):
        return parse_date(text), None
    raw = str(text).strip().replace("～", "~").replace("—", "~")
    if "~" not in raw:
        return parse_date(raw), None
    a, b = (x.strip() for x in raw.split("~", 1))
    start, end = parse_date(a), parse_date(b)
    if end < start:
        raise ValueError("结束日期早于起始日期：%s" % raw)
    return start, end


def parse_ranges(text):
    out = []
    for part in str(text or "").replace("；", ";").split(";"):
        part = part.strip()
        if not part:
            continue
        if "~" not in part:
            raise ValueError("停工期写法应为 开始~结束：%s" % part)
        a, b = (parse_date(x) for x in part.split("~", 1))
        if b < a:
            raise ValueError("停工期倒挂：%s" % part)
        out.append((a, b))
    return sorted(out)


class Calendar(object):
    """施工日历：只跳停工期，不跳周末（资料按日历天连续）。"""

    def __init__(self, stops=None):
        self.stops = stops or []

    def is_stop(self, d):
        return any(a <= d <= b for a, b in self.stops)

    def shift_out(self, d):
        while self.is_stop(d):
            d += dt.timedelta(days=1)
        return d

    def next_day(self, d):
        return self.shift_out(d + dt.timedelta(days=1))

    def add(self, d, n):
        cur = self.shift_out(d)
        for _ in range(max(0, int(n))):
            cur = self.next_day(cur)
        return cur

    def back_out(self, d):
        while self.is_stop(d):
            d -= dt.timedelta(days=1)
        return d

    def count(self, d1, d2):
        n, cur = 0, self.shift_out(d1)
        while cur <= d2:
            n += 1
            cur = self.next_day(cur)
        return n


def default_days(item, name):
    best, best_len = None, 0
    for cand in (item or "", name or ""):
        for kw, days in DEFAULT_DAYS:
            if cand and kw in cand and len(kw) > best_len:
                best, best_len = days, len(kw)
    return DEFAULT_DAYS_FALLBACK if best is None else best


def is_accept(name):
    return any(w in (name or "") for w in ACCEPT_WORDS)


def aliases_of(item, name):
    """把分项/检验批名归一到逻辑工序；长关键词优先，命中后从候选文本里扣掉。"""
    found = set()
    for text in (name or "", item or ""):
        rest = text
        for key in ALIAS_KEYS:
            if key and key in rest:
                found.add(ALIAS_TOKENS[key])
                rest = rest.replace(key, "\u0000" * len(key))
    return found


# ---------------------------------------------------------------- 模板
def read_template(path):
    wb = openpyxl.load_workbook(path)
    out = {}
    for sheet, div in DIV_SHEETS:
        if sheet not in wb.sheetnames:
            raise ValueError("模板缺少工作表：%s（%s）" % (sheet, path))
        ws = wb[sheet]
        header = [("" if c.value is None else str(c.value).strip()) for c in ws[2]]
        remark = header.index("备注") + 1 if "备注" in header else ws.max_column
        segs = [h for h in header[5:remark - 1] if h]
        labels = SEG_LABELS.get(div) or []
        if labels:                      # 部位名按域规则改名（如地基与基础第 3 段＝基础梁柱）
            segs = [labels[i] if i < len(labels) else s for i, s in enumerate(segs)]
        rows = []
        for r in range(3, ws.max_row + 1):
            name = ws.cell(row=r, column=4).value
            if name is None or not str(name).strip():
                continue
            rows.append({"row": r,
                         "sub": str(ws.cell(row=r, column=2).value or "").strip(),
                         "item": str(ws.cell(row=r, column=3).value or "").strip(),
                         "name": str(name).strip()})
        out[div] = {"sheet": sheet, "segments": segs, "seg_header": header[5:remark - 1],
                    "rows": rows, "date_col": 5, "first_seg_col": 6, "remark_col": remark}
    return out


# ---------------------------------------------------------------- 部位（段）名池与顺序
_CN = "一二三四五六七八九"
_SEG_NUM_RE = re.compile(r"^(地下)?([一二三四五六七八九十]+)层$")


def cn_num(n):
    """1..99 转中文数字（层名用）。"""
    if n < 10:
        return _CN[n - 1]
    if n < 20:
        return "十" + (_CN[n - 11] if n > 10 else "")
    return _CN[n // 10 - 1] + "十" + (_CN[n % 10 - 1] if n % 10 else "")


def num_cn(text):
    """中文数字转整数，认不出来返回 None。"""
    if not text:
        return None
    if text == "十":
        return 10
    m = _SEG_NUM_RE.match("%s层" % text)
    body = m.group(2) if m else text
    if "十" in body:
        head, _, tail = body.partition("十")
        tens = _CN.index(head) + 1 if head else 1
        return tens * 10 + (_CN.index(tail) + 1 if tail else 0)
    return _CN.index(body) + 1 if body in _CN else None


PART_LIB = []            # 用户自己加的部位名，全工具共用（界面从 数据目录\部位库.txt 读进来）


def set_part_lib(names):
    """装载部位库：加进来的部位在所有分部的「段数·部位」弹窗里都能勾。"""
    PART_LIB[:] = [str(n).strip() for n in (names or []) if str(n).strip()]


def part_lib():
    return list(PART_LIB)


def load_part_lib(path):
    if not os.path.isfile(path):
        return []
    with io.open(path, encoding="utf-8") as fh:
        return [ln.strip() for ln in fh.read().splitlines() if ln.strip()]


def save_part_lib(path, names):
    d = os.path.dirname(path)
    if d and not os.path.isdir(d):
        os.makedirs(d)
    with io.open(path, "w", encoding="utf-8") as fh:
        fh.write("\n".join(names) + ("\n" if names else ""))


def seg_pool(div, info):
    """这个分部能排的部位全集：模板已有列 + 按中文数字续排的层 + 四个立面 + 部位库。

    台账模板只给到第七层／地下二层，用户要多几层不必改模板，生成时在部位块末尾补列。
    """
    named = [(m.group(1) or "", num_cn(m.group(2))) for m in
             (_SEG_NUM_RE.match(s) for s in info["segments"]) if m]
    pool = list(info["segments"])
    if named:
        prefix = named[-1][0]
        cap = BASEMENT_POOL_MAX if prefix else SEG_POOL_MAX
        top = max(n for _p, n in named if n)
        pool += ["%s%s层" % (prefix, cn_num(k)) for k in range(top + 1, cap + 1)]
    pool += [s for s in FACADE_PARTS if s not in pool]
    return pool + [s for s in PART_LIB if s not in pool]


def next_seg_name(last):
    """部位列表末尾那个名字的下一档：十二层→十三层、地下五层→地下六层；不是层名返回 None。"""
    m = _SEG_NUM_RE.match(last or "")
    if not m:
        return None
    n = num_cn(m.group(2))
    if n is None:
        return None
    return "%s%s层" % (m.group(1) or "", cn_num(n + 1))


def seg_banned(acts, seg):
    """这个部位本身没有这道工序（垫层不记钢筋/模板）。注意「钢筋混凝土扩展基础」的混凝土施工行
    别名里也带钢筋，它是浇筑，不算被禁——否则垫层连混凝土都没了（用户：垫层要填在混凝土施工那行）。"""
    if "浇筑" in acts:
        return False
    return bool(acts & set(SEG_NO_WORK.get(seg, ())))


def seg_base_only(seg):
    """是不是地基与基础那套专有部位名（垫层／基础／基础梁柱／地下各层）。
    PART_SCOPE 那张作用范围表只管这些；用户自己加的部位（渠底、机房层、二十层）不在行内，
    模板·钢筋·混凝土按常规每层一样各出一份日期（用户：增加的部位要能被识别到资料日期）。"""
    return seg in SEG_FIXED_ORDER or seg.startswith("地下")


def in_row_scope(div, row, seg):
    """这道工序（模板行号 row）能不能落在这个部位上：作用范围只管基础那套专有名。"""
    scope = PART_SCOPE.get(div, {}).get(row)
    return scope is None or not seg_base_only(seg) or in_scope(seg, scope)


def writes_seg(div, it, seg):
    """这道工序（勾了按段）能不能落在某个部位上——作用范围＋垫层没钢筋模板这类限制都算进来。"""
    if not it.get("roll") or is_facade(it):
        return False
    if seg_banned(aliases_of(it["item"], it["name"]), seg):
        return False
    return in_row_scope(div, it.get("row"), seg)


def order_segs(div, segs):
    """铺开顺序：地基与基础按施工顺序排（垫层→基础→基础梁柱，地下部分先下后上）。"""
    if div != "地基与基础":
        return list(segs)

    def rank(s):
        if s in SEG_FIXED_ORDER:
            return (0, SEG_FIXED_ORDER.index(s), 0)
        m = _SEG_NUM_RE.match(s)
        if m and m.group(1):
            return (1, -num_cn(m.group(2)), 0)       # 地下*层：越深越先施工
        return (2, 0, 0)

    return sorted(segs, key=rank)


def is_facade(it):
    """这道工序是不是外立面施工（与楼层无关，默认按东南西北四列出日期）。"""
    text = "%s%s%s" % (it.get("sub", ""), it.get("item", ""), it.get("name", ""))
    return any(w in text for w in FACADE_WORDS)


def in_scope(seg, scope):
    """部位名落不落在这道工序的作用范围里：「地下*」这种带星的是前缀。"""
    for token in scope:
        if token.endswith("*"):
            if seg.startswith(token[:-1]):
                return True
        elif seg == token:
            return True
    return False


# ---------------------------------------------------------------- 工序清单
CHECKLIST_HEAD = ["分部", "清单序", "子分部", "分项", "检验批/施工内容", "模板行",
                  "参与(是/否)", "天数(空=默认)", "默认天数", "按段(是/否)",
                  "前置顺延(天)", "追加行(是/否)", "备注"]


def preset_items(template_path):
    """内置默认工序链（不读 Excel）：界面直接用，导出清单也用同一份。"""
    tpl = read_template(template_path)
    items = []
    for _, div in DIV_SHEETS:
        by_row = {r["row"]: r for r in tpl[div]["rows"]}
        seq, used = 0, set()
        for entry in PRESET.get(div, []):
            if entry[0] is None:
                _row, days, roll, _div, sub, item, name = entry
                src, row = {"sub": sub, "item": item, "name": name}, None
            else:
                row = entry[0]
                if row not in by_row or row in used:
                    continue
                src, used = by_row[row], used | {row}
                days, roll = entry[1], entry[2]
            seq += 1
            items.append({"div": div, "seq": seq, "sub": src["sub"], "item": src["item"],
                          "name": src["name"], "row": row, "join": True, "days": days,
                          "roll": roll, "lag": 0, "append": row is None})
    return items


def build_checklist(template_path, out_path, items=None, include_all=False):
    """把界面上那套工序（默认＝内置链）写成可编辑的《工序清单.xlsx》。

    include_all＝把模板里其余没勾上的行也列出来（行多，给要挑工序的人用）。
    """
    tpl = read_template(template_path)
    items = preset_items(template_path) if items is None else items
    wb = openpyxl.Workbook()

    ws = wb.active
    ws.title = "排期参数"
    ws.append(["分部", "起始日期(可写 起~止)", "段数(楼层)", "每段节拍(天，空=自动)",
               "可用部位(段数超出可续)", "选用部位(空=按段数取前几个)"])
    for _, div in DIV_SHEETS:
        pool = seg_pool(div, tpl[div])
        default_seg = DEFAULT_SEGMENTS.get(div, DEFAULT_SEGMENT_FALLBACK)
        ws.append([div, None, min(default_seg, len(pool)), None,
                   "、".join(pool) or "无", None])
    for col, w in zip("ABCDEF", (18, 22, 15, 20, 44, 30)):
        ws.column_dimensions[col].width = w

    for _, div in DIV_SHEETS:
        info = tpl[div]
        by_row = {r["row"]: r for r in info["rows"]}
        s = wb.create_sheet(div[:28])
        s.append(CHECKLIST_HEAD)
        used, seq = set(), 0
        for it in [x for x in items if x["div"] == div]:
            row = it.get("row")
            if row is not None:
                if row not in by_row:
                    continue
                used.add(row)
            seq += 1
            s.append([div, seq, it["sub"], it["item"], it["name"], row,
                      "是" if it.get("join") else "否", it.get("days"),
                      default_days(it["item"], it["name"]),
                      "是" if it.get("roll") else "否", it.get("lag") or 0,
                      "是" if row is None else "否", it.get("note", "")])
        if include_all:
            for r in info["rows"]:
                if r["row"] in used:
                    continue
                seq += 1
                s.append([div, seq, r["sub"], r["item"], r["name"], r["row"], "否", None,
                          default_days(r["item"], r["name"]),
                          "是" if div in ROLL_DEFAULT_YES else "否", 0, "否", ""])
        for i, w in enumerate((12, 7, 14, 14, 30, 8, 10, 12, 9, 10, 12, 11, 14)):
            s.column_dimensions[get_column_letter(i + 1)].width = w
        s.freeze_panes = "A2"

    tip = wb.create_sheet("填写说明")
    tip.append(["项", "说明"])
    for k, v in (
        ("清单序", "同一分部表里的行序＝施工顺序。可整行上下移动调整先后，程序按行序推进。"),
        ("参与", "填「是」才排日期；留「否」不影响结果，不用删行。"),
        ("模板行", "该行在《资料日期模板.xlsx》里的行号。空＝追加行，程序会把这行写进台账。"),
        ("天数", "该工序占用的施工天数（不含停工期）；0＝报验/验收当天节点。空＝取「默认天数」。"),
        ("按段", "「是」＝按《排期参数》段数逐层/逐部位出日期，写进台账的楼层列；「否」＝只写 E 列。"
               "外立面工序（外墙、幕墙、墙体节能等）不看段数，默认按 东/南/西/北 四个立面各出一天。"),
        ("前置顺延", "在本行应到的日期之后再让出几天（等检测、等拆图、等进场）。"),
        ("逻辑顺序", "程序内置 模板→钢筋→浇筑→现浇结构→砌体→构造柱、开挖→基础→防水→回填 等先后关系，"
                 "冲突自动顺延并在排期报告列出；分部之间的先后由你填的起始日期控制，程序只提示。"),
        ("垫层", "按域规则，垫层不记钢筋/模板/养护，涉及垫层的行不套用钢筋与模板前置。"),
        ("地基与基础分段", "段数 1＝垫层，2＝+基础，3＝+基础梁柱（默认 3）；地下*层自己勾进来，"
                       "施工顺序先下后上（地下三层→地下二层→地下一层）。"
                       "无筋扩展基础落在垫层/基础两列，模板·钢筋·混凝土落在基础梁柱列；"
                       "没勾基础梁柱时这几道退回落「基础」列。"),
        ("部位不够用", "段数超过模板已有列时按中文数字自动续（八层、九层…十二层；地下四层、地下五层），"
                   "生成台账在部位块末尾补列并写列头。"),
        ("模板/钢筋报验", "地基与基础、主体结构的模板安装、钢筋安装排在**同部位混凝土施工前一天**，两道同一天。"),
        ("导管敷设·等电位", "建筑电气的「导管敷设」「建筑物等电位联结」不排自己的日期：跟主体结构**同层模板/钢筋报验那天**"
                     "（＝该层浇筑前一天）同一天；当天排满 %d 条则提前一天。" % DAY_ITEM_LIMIT),
        ("接地装置·防雷引下线", "建筑电气的「接地装置安装」「防雷引下线及接闪器安装」跟地基与基础**混凝土浇筑同一天**。"),
        ("硬约束", "检验批名 ≤%d 字；单日节点 ≤%d 条；相邻节点空档 ≤%d 天，"
                 "超出会被日志生成器折页、截断或按停工跳过。" % (NAME_LIMIT, DAY_ITEM_LIMIT, MAX_GAP)),
    ):
        tip.append([k, v])
    tip.column_dimensions["A"].width = 12
    tip.column_dimensions["B"].width = 92
    wb.save(out_path)
    return out_path


def write_params(checklist_path, params, stops_text=""):
    """把界面上填的起止日期/段数/节拍同步进清单的「排期参数」表，让 Excel 和界面一致。"""
    wb = openpyxl.load_workbook(checklist_path)
    ws = wb["排期参数"]
    for r in range(2, ws.max_row + 1):
        div = ws.cell(r, 1).value
        p = params.get(str(div).strip()) if div else None
        if not p:
            continue
        if p.get("start") and p.get("end"):
            ws.cell(r, 2).value = "%s~%s" % (p["start"], p["end"])
        elif p.get("start"):
            ws.cell(r, 2).value = p["start"]
            ws.cell(r, 2).number_format = "yyyy-mm-dd"
        if p.get("segments") is not None:
            ws.cell(r, 3).value = p["segments"]
        if p.get("pitch"):
            ws.cell(r, 4).value = p["pitch"]
        if p.get("seg_pick"):
            ws.cell(r, 6).value = "、".join(p["seg_pick"])
    if stops_text:
        ws.cell(1, 7).value = "停工期"
        ws.cell(2, 7).value = stops_text
    wb.save(checklist_path)
    return checklist_path


def read_checklist(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    if "排期参数" not in wb.sheetnames:
        raise ValueError("清单缺少「排期参数」表：%s" % path)
    params = {}
    for r in wb["排期参数"].iter_rows(min_row=2, values_only=True):
        if not r or not r[0]:
            continue
        start, end = parse_span(r[1])
        pick = [x.strip() for x in str(r[5] or "").replace(",", "、").replace("，", "、").split("、")
                if x.strip()] if len(r) > 5 else []
        params[str(r[0]).strip()] = {"start": start, "end": end,
                                     "segments": int(r[2] or 0),
                                     "pitch": int(r[3] or 0), "seg_pick": pick}
    items = []
    for sheet in wb.sheetnames:
        if sheet in ("排期参数", "填写说明"):
            continue
        for i, r in enumerate(wb[sheet].iter_rows(min_row=2, values_only=True), start=1):
            if not r or not r[4]:
                continue
            joined = [str(x or "").strip() for x in r[:13]]
            item = {
                "div": joined[0], "seq": int(joined[1]) if joined[1] else i,
                "sub": joined[2], "item": joined[3], "name": joined[4],
                "row": int(joined[5]) if joined[5] else None,
                "join": joined[6] in YES,
                "days": int(joined[7]) if joined[7] else default_days(joined[3], joined[4]),
                "roll": joined[9] in YES, "lag": int(joined[10] or 0),
            }
            if joined[11] in YES or item["row"] is None:
                item["append"] = True
            items.append(item)
    return params, items


def reconcile_rows(items, template_path):
    """清单里的「模板行」是死行号：模板被改过（比如中间插了一行）就会整体错位。
    行号对不上名字时按「子分部+分项+检验批」唯一命中就回正，认不出来的原样留着报给用户。"""
    tpl = read_template(template_path)
    fixed, unmatched = [], []
    for it in items:
        if it.get("append") or it.get("row") is None:
            continue
        info = tpl.get(it["div"])
        if info is None:
            unmatched.append((it["name"], it["row"]))
            continue
        cur = {r["row"]: r for r in info["rows"]}.get(it["row"])
        if cur is not None and cur["name"] == it["name"]:
            continue
        hit = [r for r in info["rows"]
               if (r["sub"], r["item"], r["name"]) == (it["sub"], it["item"], it["name"])]
        if len(hit) == 1:
            fixed.append((it["name"], it["row"], hit[0]["row"]))
            it["row"] = hit[0]["row"]
        else:
            unmatched.append((it["name"], it["row"]))
    return fixed, unmatched


def seg_work(acts):
    """这道工序是不是真在某个部位上干的活（日期要铺到部位列上），而不是放线、验槽、验收那类。"""
    return bool(acts & set(SEG_WORK_ALIASES))


def _pour_row(div, info, seg, rows=()):
    """模板里能做这个部位的那道浇筑检验批：优先补在工序表里已有同一分项的那一行下面
    （模板·钢筋排的是「钢筋混凝土扩展基础」，混凝土就补同分项那行，别串到「无筋扩展基础」去），
    其次任意一道别名带「浇筑」、这个部位没被禁（垫层照样浇混凝土）、作用范围也包容它的行。"""
    item_of = {r["row"]: r["item"] for r in info["rows"]}
    used = [it.get("row") for it in rows if it.get("row") in item_of]
    cands = []
    for r in info["rows"]:
        acts = aliases_of(r["item"], r["name"])
        if "浇筑" not in acts or seg_banned(acts, seg) or is_accept(r["name"]):
            continue
        if not in_row_scope(div, r["row"], seg):
            continue
        peers = [u for u in used if item_of[u] == r["item"]]
        cands.append((0 if peers else 1,
                      min(abs(u - r["row"]) for u in peers) if peers else 0, r["row"], r))
    return min(cands)[3] if cands else None


# ---------------------------------------------------------------- 排期
class Schedule(object):
    def __init__(self):
        self.dates = {}     # (分部, 键, 段名或 None) -> date；键＝模板行 或 ("追加", 分部, 清单序)
        self.new_rows = {}  # 键 -> {sub, item, name}
        self.span = {}
        self.notes = []
        self.errors = []
        self.peak_day = 0
        self.gap_max = 0


class Scheduler(object):
    def __init__(self, template_path, params, items, stops=None, enforce_order=True):
        self.tpl = read_template(template_path)
        self.params = params
        self.items = [it for it in items if it.get("join")]
        self.cal = Calendar(stops)
        self.enforce_order = enforce_order
        self.pours = {}         # (分部, 段名（None＝不分层）) -> 该段混凝土浇筑日
        self.reports = {}       # (分部, 段名) -> 该段模板/钢筋报验日（＝浇筑前一天）
        self.noted_skip = set()  # 已提示过的「某部位没这道工序」

    def run(self):
        out = Schedule()
        grouped = {}
        for it in self.items:
            grouped.setdefault(it["div"], []).append(it)
        for rows in grouped.values():
            rows.sort(key=lambda x: x["seq"])

        order = [d for d in DIV_ORDER if d in grouped] + [d for d in grouped if d not in DIV_ORDER]
        done = {}
        for div in order:
            info = self.tpl.get(div)
            if info is None:
                out.errors.append("%s：模板里没有这个分部，整段跳过" % div)
                continue
            p = self.params.get(div) or {}
            start = p.get("start")
            if not start:
                out.notes.append("%s：没填起始日期，跳过 %d 行" % (div, len(grouped[div])))
                continue
            if self.enforce_order:
                start = self._check_predecessor(div, start, done, out)

            segs = self._pick_segs(div, info, p, out)
            self._roll_on(div, grouped[div], segs, out)
            rows = self._auto_join(div, grouped[div], info, segs, out)
            target = p.get("end")
            pitch = int(p.get("pitch") or 0)
            end_all, used_pitch, extra = self._fit_div(div, rows, info, start,
                                                       segs, pitch, target, out)
            if target and end_all > target:
                out.errors.append("%s：%s→%s 这一段（扣掉停工期只剩 %d 天）排不完你勾的 %d 道工序，"
                                  "已按最快节拍排到 %s，还是超出结束日期 %d 天——请加长区间、"
                                  "少勾几行或改小天数"
                                  % (div, start, target, self.cal.count(start, target),
                                     len(rows), end_all, (end_all - target).days))
            elif target and (target - end_all).days > 3:
                out.notes.append("%s：排到 %s，比你填的结束日期 %s 早 %d 天，"
                                 "已按节拍 %d 天/段摊开到空档不超 %d 天的上限，"
                                 "剩余请自行加长天数或「前置顺延」"
                                 % (div, end_all, target, (target - end_all).days,
                                    used_pitch or 1, MAX_GAP))
            elif target:
                out.notes.append("%s：按起止日期摊开，节点间隔 %s 天、节拍 %s 天/段，没超出结束日期"
                                 % (div, extra or 0, used_pitch or 1))
            done[div] = (start, end_all)
            out.span[div] = (start, end_all)

        self._load_check(out)
        self._gap_check(out)
        return out

    def _pick_segs(self, div, info, p, out):
        """本次要排的部位：界面勾了就用勾的（可以勾模板没有的层，生成时补列），
        没勾就按段数取部位池前 N 个（1＝垫层、2＝+基础…）。"""
        pool = seg_pool(div, info)
        picked = [s for s in (p.get("seg_pick") or []) if s in pool]
        if picked:
            return order_segs(div, picked)
        seg_count = int(p.get("segments") or 0)
        if seg_count > len(pool):
            out.errors.append("%s：段数 %d 超过部位池 %d（%s…%s）"
                              % (div, seg_count, len(pool), pool[0], pool[-1]))
            seg_count = len(pool)
        return order_segs(div, pool[:seg_count])

    def _roll_on(self, div, rows, segs, out):
        """勾了部位，可「按段」没打勾（从界面加进来的检验批在基础这类分部默认不按段）：
        模板·钢筋·混凝土·砌体这类本来就在部位上干的活改成按段，不然新加的部位一列都出不来。"""
        if not segs:
            return
        for it in rows:
            if it.get("roll") or is_facade(it):
                continue
            if not seg_work(aliases_of(it["item"], it["name"])):
                continue
            it["roll"] = True
            out.notes.append("%s：「%s」没勾「按段」，但你选了 %d 个部位（%s），"
                             "改成按部位铺日期（不分层请在工序表里取消这道）"
                             % (div, it["name"], len(segs), "、".join(segs)))

    def _auto_join(self, div, rows, info, segs, out):
        """勾了某个部位，可工序表里没有任何一行能落在它上面（用户：基础分部生成出来没有垫层，
        部位库里新加的「渠底」「机房层」也一样）：把模板里能做它的浇筑检验批自动补进工序；
        补不了的在报告里讲明白，不能让那一列静默消失。"""
        before = set(AUTO_JOIN_BEFORE)
        for seg in segs:
            if any(writes_seg(div, it, seg) for it in rows):
                continue
            src = _pour_row(div, info, seg, rows)
            if src is None:
                out.notes.append("%s：部位「%s」没有任何工序落在上面，台账里这一列会被裁掉——"
                                 "请在工序表里勾上能做这个部位的检验批" % (div, seg))
                continue
            if any(it.get("row") == src["row"] for it in rows):
                out.notes.append("%s：部位「%s」跟工序表里的「%s」对不上（那道只做「%s」这类部位），"
                                 "这一列不会有日期；要它就另勾能做它的检验批"
                                 % (div, seg, src["name"],
                                    "、".join(PART_SCOPE.get(div, {}).get(src["row"]) or ())))
                continue
            it = {"div": div, "seq": 0, "sub": src["sub"], "item": src["item"],
                  "name": src["name"], "row": src["row"], "join": True,
                  "days": default_days(src["item"], src["name"]), "roll": True, "lag": 0}
            at = len(rows)                        # 行序＝施工顺序：浇筑要在开挖之后、报验之前
            for i, r in enumerate(rows):
                if aliases_of(r["item"], r["name"]) & before:
                    at = i
                    break
            rows.insert(at, it)
            for i, r in enumerate(rows):
                r["seq"] = i + 1
            out.notes.append("%s：部位「%s」在工序表里没有对应检验批，已自动补上「%s」，"
                             "不然台账里这个部位没有日期" % (div, seg, src["name"]))
        return rows

    def _fit_div(self, div, rows, info, start, segs, pitch, target, out):
        """填了结束日期＝那是硬上限：节拍从 1 天往上试，一旦排过头、或分部内部出现＞30 天
        的真实空档（第一步会整天跳过），就退回上一档，不排过你填的终点。"""
        if pitch:                       # 用户填了节拍＝尊重他的值，不自动拉长
            return self._commit(div, rows, info, start, segs, pitch, 0, out), pitch, 0
        if not target:
            return (self._commit(div, rows, info, start, segs, DEFAULT_PITCH, 0, out)
                    , DEFAULT_PITCH, 0)
        room = self.cal.count(start, target)
        floor = len(out.notes)      # 试探轮次的提示只保留最后采用的那一轮
        p, scan = 1, max(1, min(room, MAX_GAP))
        if len(segs) > 1:
            for cand in range(2, scan + 1):
                if not self._probe(div, rows, info, start, segs, cand, 0, target, out, floor):
                    break
                p = cand
        extra = 0
        if len(rows) > 1:
            for cand in range(1, scan + 1):
                if not self._probe(div, rows, info, start, segs, p, cand, target, out, floor):
                    break
                extra = cand
        return (self._commit(div, rows, info, start, segs, p, extra, out, floor), p, extra)

    def _clear_div(self, div, out, marks=None):
        for key in [k for k in out.dates if k[0] == div]:
            del out.dates[key]
        # 本分部记给「跟随工序」用的日期也一起清，否则上一轮试探的日期会被 min() 留下来
        for table in (self.pours, self.reports):
            for k in [k for k in table if k[0] == div]:
                del table[k]
        if marks is not None:
            del out.notes[marks:]
        for k in [x for x in self.noted_skip if x[0] == div]:
            self.noted_skip.discard(k)

    def _probe(self, div, rows, info, start, segs, p, extra, target, out, floor=None):
        """试一组（节拍, 工序间隔）：排过头或留下＞30 天空档就整轮撤回，别把脏日期留在台账里。"""
        if floor is None:
            floor = len(out.notes)
        saved = (dict(self.pours), dict(self.reports))
        self._clear_div(div, out, floor)
        end_all = self._run_div(div, rows, info, start, segs, p, extra, out)
        if end_all > target or self._div_idle(div, out) > MAX_GAP:
            self._clear_div(div, out, floor)
            self.pours, self.reports = saved
            return False
        return True

    def _commit(self, div, rows, info, start, segs, p, extra, out, floor=None):
        if floor is None:
            floor = len(out.notes)
        self._clear_div(div, out, floor)
        return self._run_div(div, rows, info, start, segs, p, extra, out)

    def _div_idle(self, div, out):
        days = sorted({v for k, v in out.dates.items() if k[0] == div})
        return max([self.cal.count(a, b) - 2 for a, b in zip(days, days[1:])], default=0)

    def _run_div(self, div, rows, info, start, segs, pitch, extra, out):
        """排一个分部，返回最后一天。segs＝本次要排的部位；pitch＝逐段铺开时每段隔几天；
        extra＝工序之间多让几天。"""
        known = {r["row"] for r in info["rows"]}
        report_wait = []      # 模板/钢筋行：先攒着，等本分部浇筑排完再落到浇筑前一天
        pour_seg = {}         # 本分部每段的浇筑日期
        seg_hist = {}
        last_end = {}
        cursor = self.cal.shift_out(start)
        end_all = cursor
        for it in rows:
            key = it["row"]
            if it.get("append"):
                key = ("追加", div, it["seq"])
                out.new_rows[key] = {"sub": it["sub"], "item": it["item"], "name": it["name"]}
            elif key is None or key not in known:
                out.errors.append("%s：%s 的模板行 %s 在模板里不存在，跳过" % (div, it["name"], it["row"]))
                continue
            if len(it["name"]) > NAME_LIMIT:
                out.errors.append("%s：%s %d 字＞%d 字，日记会折页，请改短名称"
                                  % (div, it["name"], len(it["name"]), NAME_LIMIT))

            acts = aliases_of(it["item"], it["name"])
            need = cursor
            if is_accept(it["name"]) and end_all > cursor:
                need = end_all
            for req_day, gap in self._required(acts, it, last_end):
                if req_day > need:
                    out.notes.append("%s：%s 等前置，顺延到 %s" % (div, it["name"], req_day))
                    need = req_day
            need = self.cal.shift_out(need)
            end = need if (it["days"] <= 0 or is_accept(it["name"])) \
                else self.cal.add(need, it["days"] - 1)
            end = self.cal.add(end, it["lag"])
            end_all = max(end_all, end)
            for a in acts | {it["name"]}:
                if last_end.get(a, end) < end:
                    last_end[a] = end

            rule = self._follow_of(div, it["name"])
            if rule:
                dates = self._follow_days(div, out, it, rule, end)
            else:
                roll = (list(FACADE_PARTS) if is_facade(it)
                        else (segs if it["roll"] else []))
                dates = self._roll_days(div, it, acts, roll, need, end, pitch, out)
            step = self._step_of(div, acts)
            deferred = (div in PRE_POUR_REPORT and not step and not rule
                        and not is_accept(it["name"])
                        and "浇筑" not in acts and acts & set(("钢筋", "模板")))
            if deferred:
                report_wait.append((key, dates))       # 等本分部浇筑排完再落日期
                dates = {}
            elif step and not rule:
                dates = self._step_days(div, it, step, dates, seg_hist, out)
            if "浇筑" in acts and not step and not deferred:
                for seg, d in dates.items():
                    pour_seg[seg] = min(pour_seg.get(seg, d), d)
                    self.pours[(div, seg)] = min(self.pours.get((div, seg), d), d)
            for seg, d in dates.items():
                out.dates[(div, key, seg)] = d
                end_all = max(end_all, d)
            for a in acts:
                seg_hist.setdefault(a, {}).update(dates)
            last = max(dates.values()) if dates else end
            cursor = self.cal.next_day(self.cal.add(last, extra) if extra else last)
        lines = []
        for rkey, fallback in report_wait:      # 模板/钢筋报验＝该段混凝土施工前一天
            moved = []
            for seg, d in fallback.items():
                base = pour_seg.get(seg, pour_seg.get(None) if seg is None else None)
                if base is None and seg is None and pour_seg:
                    base = min(pour_seg.values())
                day = self.cal.back_out(base - dt.timedelta(days=PRE_POUR_GAP)) if base else d
                out.dates[(div, rkey, seg)] = day
                self.reports[(div, seg)] = min(self.reports.get((div, seg), day), day)
                end_all = max(end_all, day)
                if day != d and base:
                    moved.append("%s %s" % (seg or "不分层", day))
            if moved:
                lines.append("%s：%s" % (self._row_name(info, rkey), "、".join(moved)))
        if lines:
            out.notes.append("%s：模板、钢筋报验与混凝土施工同一天做不了，统一排在浇筑前一天（%s）"
                             % (div, "；".join(lines)))
        return end_all

    @staticmethod
    def _row_name(info, key):
        if isinstance(key, tuple):
            return "自定义节点"
        return next((r["name"] for r in info["rows"] if r["row"] == key), "该工序")

    def _roll_days(self, div, it, acts, segs, need, end, pitch, out):
        """常规铺开：不分层只写 E 列；分层按节拍逐段往后推。垫层段不写钢筋/模板。"""
        if not segs:
            return {None: end}
        scope = PART_SCOPE.get(div, {}).get(it["row"])
        if scope:
            hit = [s for s in segs if in_row_scope(div, it["row"], s)]
            if not hit:
                hit = [c for c in SCOPE_FALLBACK.get(div, ()) if c in segs][:1]
            if not hit and segs:
                out.notes.append("%s：%s 属于「%s」部位，这次选的部位（%s）里没有，这行不写日期；"
                                 "要它就改段数或勾选部位"
                                 % (div, it["name"], "、".join(scope), "、".join(segs)))
            segs = hit
            if not segs:
                return {}
        floor_days = self.cal.count(need, end)
        if pitch < floor_days:
            out.notes.append("%s：%s 单层占 %d 天但节拍 %d 天，上下层工序重叠（搭接施工）"
                             % (div, it["name"], floor_days, pitch))
        dates = {}
        for k, seg in enumerate(segs):
            if seg_banned(acts, seg):
                if (div, seg) not in self.noted_skip:
                    self.noted_skip.add((div, seg))
                    out.notes.append("%s：「%s」部位按域规则没有钢筋/模板，这些行在该列不写日期"
                                     % (div, seg))
                continue
            dates[seg] = self.cal.add(end, k * pitch)
        return dates

    @staticmethod
    def _step_of(div, acts):
        """这道工序是不是「跟着同部位那道工序 +N 天」走（构造柱＝本层填充墙砌体+1）。"""
        return next(((pre, gap) for a, (pre, gap) in SEG_STEP.get(div, {}).items()
                     if a in acts), None)

    def _step_days(self, div, it, step, dates, seg_hist, out):
        """按 SEG_STEP 落日期：同部位那道前置的日期 + N 天（构造柱＝本层填充墙砌体+1）。"""
        base = seg_hist.get(step[0])
        if not base:
            return dates
        moved = {seg: self.cal.add(base[seg], step[1])
                 for seg in dates if seg in base}
        if not moved:
            return dates
        dates.update(moved)
        out.notes.append("%s：%s 按同部位的「%s」+%d 天（%s）"
                         % (div, it["name"], step[0], step[1],
                            "、".join("%s %s" % (s or "不分层", d)
                                      for s, d in sorted(moved.items(), key=lambda kv: str(kv[0])))))
        return dates

    @staticmethod
    def _follow_of(div, name):
        """这道工序是不是跟着别的分部日期走：返回 (源分部, 浇筑/报验, 偏移天)。"""
        for word, rule in FOLLOW.get(div, {}).items():
            if word in name:
                return rule
        return None

    def _follow_days(self, div, out, it, rule, fallback_end):
        """按别的分部那天的日期落：规则说逐段且这行勾了「按段」就逐段抄源分部的段，
        否则只写 E 列（取源里最早那天）。当天排满 7 条写不进时提前一天（日志每天最多 7 条）。"""
        src_div, kind, gap, per_seg = rule
        src = self.reports if kind == "报验" else self.pours
        avail = {seg: d for (d_, seg), d in src.items() if d_ == src_div}
        if not avail:
            out.notes.append("%s：%s 找不到「%s」的%s日期（那个分部没填起始日期或没排这道），"
                             "改按本分部顺序排" % (div, it["name"], src_div, kind))
            return {None: fallback_end}
        if per_seg and it["roll"] and src_div in self.tpl:
            segs = order_segs(src_div, [s for s in seg_pool(src_div, self.tpl[src_div])
                                        if s in avail]) or [None]
        else:
            segs = [None]
        if segs == [None] and kind == "浇筑":
            # 「基础混凝土浇筑」不含垫层：垫层先浇，接地·防雷引下线是随基础钢筋埋的
            anchor = {s: d for s, d in avail.items() if s not in POUR_ANCHOR_SKIP} or avail
        else:
            anchor = avail
        dates, moved = {}, []
        for seg in segs:
            want = avail.get(seg, min(anchor.values()) if seg is None else None)
            if want is None:
                out.notes.append("%s：%s 没有「%s」%s 那一段的%s日期，按本分部顺序排"
                                 % (div, it["name"], src_div, seg or "不分层", kind))
                dates[seg] = fallback_end
                continue
            want = self.cal.add(want, gap)
            day = self.cal.shift_out(want)
            if self._load_on(out, day) >= DAY_ITEM_LIMIT:
                day = self.cal.back_out(want - dt.timedelta(days=1))
                moved.append("%s %s→%s" % (seg or "不分层", want, day))
            dates[seg] = day
        detail = "、".join("%s %s" % (s or "不分层", d) for s, d in dates.items())
        how = "逐段跟随" if len(dates) > 1 else "跟随"
        if moved:
            out.notes.append("%s：%s %s「%s」的%s同一天，当天排满 %d 条的提前一天（%s）"
                             % (div, it["name"], how, src_div, kind, DAY_ITEM_LIMIT,
                                "、".join(moved)))
        else:
            out.notes.append("%s：%s %s「%s」的%s同一天（%s）"
                             % (div, it["name"], how, src_div, kind, detail))
        return dates

    @staticmethod
    def _load_on(out, d):
        return sum(1 for v in out.dates.values() if v == d)

    def _required(self, acts, it, last_end):
        reqs = []
        for a in acts:
            for pre, gap in DEPENDENCIES.get(a, []):
                if any(w in it["name"] for w in NO_REBAR_WORDS) and pre in ("模板", "钢筋"):
                    continue
                day = last_end.get(pre)
                if day:
                    reqs.append((self.cal.add(day, gap), gap))
        return reqs

    def _check_predecessor(self, div, start, done, out):
        rule = FOLLOW_OF.get(div)
        if not rule:
            return start
        prev, ratio = rule
        if prev not in done:
            return start
        p_start, p_end = done[prev]
        need = p_start + dt.timedelta(days=int((p_end - p_start).days * ratio))
        if start >= need:
            return start
        if ratio >= 1.0:
            out.notes.append("%s：起始 %s 早于「%s」完成 %s，逻辑上应等该分部完工再排"
                             % (div, start, prev, p_end))
        else:
            out.notes.append("%s：起始 %s 早于「%s」进度 %d%%（约 %s），可能偏早"
                             % (div, start, prev, int(ratio * 100), need))
        return start

    def _load_check(self, out):
        load = {}
        for d in out.dates.values():
            load[d] = load.get(d, 0) + 1
        out.peak_day = max(load.values()) if load else 0
        for d, n in sorted([(d, n) for d, n in load.items() if n > DAY_ITEM_LIMIT])[:15]:
            out.notes.append("%s 当天 %d 个节点＞每日 %d 条，日志生成器会截断多余条"
                             % (d, n, DAY_ITEM_LIMIT))

    def _gap_check(self, out):
        days = sorted(out.dates.values())
        out.gap_max = max([(b - a).days for a, b in zip(days, days[1:])], default=0)
        real, stopped = [], []
        for a, b in zip(days, days[1:]):
            if (b - a).days <= MAX_GAP:
                continue
            idle = self.cal.count(a, b) - 2      # 中间既没排活、又不在停工期的天数
            (real if idle > MAX_GAP else stopped).append((a, b, idle))
        for a, b, idle in real[:5]:
            out.notes.append("空档 %s→%s 共 %d 天，其中 %d 天非停工＞%d 天，"
                             "第一步会当停工跳过；请缩短节拍或在中间补节点"
                             % (a, b, (b - a).days, idle, MAX_GAP))
        if len(real) > 5:
            out.notes.append("另有 %d 段同类空档未列出" % (len(real) - 5))
        if real:
            out.notes.append("以上 %d 段合计 %d 天不会出现在日志里；若这些天确实停工，"
                             "请把它们填进「停工期」" % (len(real), sum(i for _, _, i in real)))
        for a, b, idle in stopped[:3]:
            out.notes.append("%s→%s 日历上隔 %d 天，但中间只有 %d 天非停工，属正常停工"
                             % (a, b, (b - a).days, idle))
        if len(stopped) > 3:
            out.notes.append("另有 %d 段停工覆盖的空档未列出" % (len(stopped) - 3))


# ---------------------------------------------------------------- 输出
def ledger_layout(tpl, schedule):
    """这次台账里每个分部要出现的部位列：模板已有的按原列序，模板没有的（加层、四立面）排在块末尾。"""
    layout = {}
    for div, info in tpl.items():
        need = []
        for (d, _k, s) in sorted(schedule.dates, key=str):
            if d == div and s is not None and s not in need:
                need.append(s)
        pool = seg_pool(div, info)
        known = [s for s in info["segments"] if s in need]
        extra = [s for s in pool if s in need and s not in known]
        odd = sorted(s for s in need if s not in pool)      # 用户自己编的部位名
        layout[div] = known + extra + odd
    return layout


def _reset_view(ws, head_rows=2):
    """裁剪完把视图复位：模板存下来时冻结在第 125 行、选区停在 B138、筛选区还写着 163 行，
    用户打开生成的台账就落在一片空行上（「生成后默认位置不是第一行」）。"""
    ws.freeze_panes = "A%d" % (head_rows + 1)
    sv = ws.sheet_view
    sv.topLeftCell = "A1"
    at = "A%d" % (head_rows + 1)
    for sel in sv.selection:
        sel.activeCell = at
        sel.sqref = at
    if not sv.selection:
        sv.selection.append(Selection(activeCell=at, sqref=at))
    if ws.auto_filter.ref:
        ws.auto_filter.ref = "A%d:%s%d" % (head_rows, get_column_letter(ws.max_column), ws.max_row)


def write_ledger(template_path, out_path, schedule):
    """填台账并裁剪：部位列只留这次用得到的（模板没有的补列），一行日期都没有的检验批整行删掉。"""
    tpl = read_template(template_path)
    wb = openpyxl.load_workbook(template_path)
    layout = ledger_layout(tpl, schedule)
    seg_col = {}
    added = 0
    for div, info in tpl.items():                     # 1) 先把部位列摆平
        ws = wb[info["sheet"]]
        first = info["first_seg_col"]
        keep = [i for i, s in enumerate(info["segments"]) if s in layout[div]]
        for i in range(len(info["segments"]) - 1, -1, -1):
            if i not in keep:
                ws.delete_cols(first + i)             # 从右往左删，列号不会串位
        extra = len(layout[div]) - len(keep)
        if extra > 0:
            ws.insert_cols(first + len(keep), extra)
            style_from = first + len(keep) - 1 if keep else info["date_col"]
            for r in range(1, ws.max_row + 1):        # 新列沿用左边那列的边框/底色
                base = ws.cell(row=r, column=style_from)
                if base.has_style:
                    for j in range(extra):
                        ws.cell(row=r, column=first + len(keep) + j)._style = copy(base._style)
            added += extra
        for j, s in enumerate(layout[div]):
            ws.cell(row=2, column=first + j).value = s
            seg_col[(div, s)] = first + j

    appended = {}
    written = 0
    for (div, key, seg), d in sorted(schedule.dates.items(), key=lambda kv: str(kv[0])):
        info = tpl.get(div)
        if info is None:
            continue
        if isinstance(key, tuple):
            if key not in appended:
                ws = wb[info["sheet"]]
                row = ws.max_row + 1
                meta = schedule.new_rows.get(key, {})
                ws.cell(row=row, column=1).value = div
                ws.cell(row=row, column=2).value = meta.get("sub", "")
                ws.cell(row=row, column=3).value = meta.get("item", "")
                ws.cell(row=row, column=4).value = meta.get("name", "")
                appended[key] = row
            row = appended[key]
        else:
            row = key
        col = info["date_col"] if seg is None else seg_col.get((div, seg))
        if col is None:
            continue
        cell = wb[info["sheet"]].cell(row=row, column=col)
        cell.value = dt.datetime(d.year, d.month, d.day)
        cell.number_format = "yyyy-mm-dd"
        written += 1

    dropped = cut = 0
    for div, info in tpl.items():
        ws = wb[info["sheet"]]
        alive = [info["date_col"]] + [seg_col[(div, s)] for s in layout[div]]
        for r in range(ws.max_row, 2, -1):            # 一个日期都没有的行删掉
            if any(ws.cell(row=r, column=c).value not in (None, "") for c in alive):
                continue
            ws.delete_rows(r)
            dropped += 1
        cut += len(info["segments"]) - len([s for s in layout[div] if s in info["segments"]])
        _reset_view(ws)
    schedule.notes.append("台账只保留排到日期的部分：%d 个日期格，删掉 %d 行没日期的检验批、"
                          "%d 个没用到的部位列%s"
                          % (written, dropped, cut,
                             "，补了 %d 个模板没有的部位列" % added if added else ""))
    wb.save(out_path)
    return written, len(appended)


def write_report(schedule, out_path, header_lines):
    lines = list(header_lines)
    lines.append("")
    lines.append("—— 分部起止 ——")
    for div in DIV_ORDER:
        if div in schedule.span:
            a, b = schedule.span[div]
            n = sum(1 for k in schedule.dates if k[0] == div)
            lines.append("  %-8s %s → %s  跨 %3d 天  节点 %d 个" % (div, a, b, (b - a).days + 1, n))
    days = sorted(schedule.dates.values())
    if days:
        lines.append("  总跨度 %s → %s 共 %d 天" % (days[0], days[-1], (days[-1] - days[0]).days + 1))
    lines.append("")
    lines.append("—— 提示 %d 条（逻辑顺序 / 每日超载 / 空档）——" % len(schedule.notes))
    if schedule.notes:
        lines.extend("  · " + n for n in schedule.notes)
    else:
        lines.append("  无")
    lines.append("")
    lines.append("—— 错误 %d 条（这些行不会写日期）——" % len(schedule.errors))
    if schedule.errors:
        lines.extend("  ! " + e for e in schedule.errors)
    else:
        lines.append("  无")
    text = "\n".join(str(x) for x in lines) + "\n"
    with io.open(out_path, "w", encoding="utf-8") as f:
        f.write(text)
    return text
