# -*- coding: utf-8 -*-
"""日期生成器 —— 只填各分部起始日期，自动排出检验批日期，产出《资料日期.xlsx》。

产出的台账直接交给《施工日志生成器》第一步使用。
工序（施工节点、天数、参与与否）直接在本窗口里改，不需要打开 Excel；
「导出/导入工序清单」只是给要批量编辑的人留的口子。
"""
import datetime as dt
import io
import os
import shutil
import sys
import tkinter as tk
import traceback
from tkinter import filedialog, messagebox, ttk

import core
from defaults import DEFAULT_SEGMENTS, DEFAULT_SEGMENT_FALLBACK, DIV_ORDER, FACADE_PARTS, \
    ROLL_DEFAULT_YES

DATA_DIRNAME = "日期生成器数据"
TEMPLATE_NAME = "资料日期模板.xlsx"
CHECKLIST_NAME = "工序清单.xlsx"
LEDGER_NAME = "资料日期.xlsx"
REPORT_NAME = "排期报告.txt"
PART_LIB_NAME = "部位库.txt"

BG, CARD, LINE = "#f2f4f7", "#ffffff", "#d8dee7"
INK, MUTED = "#1f2933", "#6b7683"
ACCENT, ACCENT_DK = "#1a6fbf", "#14568f"
NEED_BG, OK_BG, HEAD_BG = "#fff3cd", "#e8f5ee", "#eaeef4"
FONT = "Microsoft YaHei"

USAGE_NAME = "使用说明.txt"
USAGE_TEXT = """日期生成器 使用说明（简单版）

1. 在「① 各分部起止日期」里双击第二列填日期，黄色行＝还没填。
   只填开始（2023-3-31）＝从这天往下排；填起止（2023-3-31~2023-6-20）＝把节点摊满这一段，
   结束日期是硬上限：压到最快节拍也排不完会提示你，但不会排到结束日期之后。
   段数（单击这一格可以勾选部位）：这个分部按几层（几个部位）铺开，不分层填 0；
   地基与基础、主体结构默认给 3，其余分部默认 0（屋面这类一次做完的填在「日期（不分层）」那列）。
   地基与基础 1＝垫层、2＝垫层+基础、3＝再加基础梁柱、4＝再加地下一层，段数 6 就是地下一层~地下三层；
   排的时候按「先下后上」：地下三层最先施工、地下一层最后，数字越大越深越先做。
   垫层、基础的日期都写在「混凝土施工」那一行（模板、钢筋是基础及以上才有的）。
   模板的部位列只到主体七层、基础地下二层；要八层、九层或地下三层以上，在弹窗里直接勾，
   生成台账时会自动往后补列。
   部位弹窗读的是「部位库」：库里有模板原有的部位、按中文数字续排的层，也有你自己加的部位，
   所有分部共用一份，存在 日期生成器数据\\部位库.txt。弹窗下面「新部位」输名字（如 十五层、施工段一）
   点「加入部位库并勾上」就能用；「取前 N 个」填的数超过库里现有部位时，会自动按层名往后续（十二层→十三层）。
   自己加的部位（机房层、屋面层、渠底、施工段一…）跟层一样：勾上就在台账里成列，
   模板·钢筋·混凝土逐段各出一份日期；「垫层／基础／基础梁柱／地下各层」才受基础那套部位限制。
   外墙、幕墙、墙体节能这类外立面工序不用勾部位，自动按东、南、西、北四个立面铺日期。
   每段节拍：上下层隔几天，留空＝自动算。

2. 「② 工序」是选中分部后要排的施工节点，一般不用动。
   点「参与 / 按段」两格直接打勾或取消；双击「天数」改这道工序占几天（0＝当天完成的报验节点）；
   双击「前置顺延」加等待天数；「添加检验批…」从这个分部的模板检验批里多选补进来，
   弹窗里的筛选框输两个字（如「电缆」）就只剩相关检验批；
   「上移 / 下移」＝改施工顺序（行序就是施工顺序）。

3. 停工期写在上面输入框里，多段用分号，例如 2023-6-21~2024-6-6;2024-7-13~2024-12-12。
   只跳停工期，不跳周末；结束日期早于开始日期会提示「停工期倒挂」。

4. 点「生成资料日期台账」→ 得到 日期生成器数据\\资料日期.xlsx 和 排期报告.txt；
   「③ 排期预览」显示每个分部从哪天到哪天、几个节点、有什么提示。
   生成的台账只保留排到日期的部分：没日期的检验批整行删掉，没用到的部位整列删掉。
   每个分部表打开就停在第 3 行（前两行表头冻结），筛选区跟着留下的行数收，不会一打开是一片空行。
   把《资料日期.xlsx》交给《施工日志生成工具》第一步即可。天气由日志生成工具处理，本工具不管。

内置的排期规则（不用设置）：
  · 模板、钢筋报验排在同一天＝该部位混凝土施工的前一天（前一天报验、次日浇筑）。
  · 现浇结构默认不排，需要就在工序里加。
  · 构造柱浇筑＝同层填充墙砌体 +1 天。
  · 垫层不记钢筋、模板、养护；基础（含基础梁柱、地下各层）要记模板、钢筋。
  · 导管敷设、建筑物等电位联结跟着主体每层的模板·钢筋报验走：同一天，那天排满 7 条才提前一天。
  · 接地装置安装、防雷引下线及接闪器安装＝和基础混凝土浇筑同一天，不分层只写一个日期
    （垫层先浇那一层不算，取基础那次）。
  · 地基与基础默认工序是「钢筋混凝土扩展基础」的模板安装·钢筋安装·混凝土施工三行：
    混凝土施工这行按部位逐段出日期（垫层、基础、基础梁柱、地下各层都填在它上面），
    模板·钢筋只落基础及以上的部位，日期＝该部位浇筑前一天。
    没勾基础梁柱时模板·钢筋·混凝土退回落在「基础」上，不会没日期。
  · 勾了某个部位（如垫层、渠底）可工序表里没有任何一行能落在它上面，会自动把能做它的浇筑
    检验批补进工序（优先补在同分项那行，基础分部补「混凝土施工」），排在土方开挖之后、
    模板/钢筋报验之前，台账里那一列不会静默消失；报告里会写明补了哪道。
    补不了的（这行已经勾过或模板里没有对应检验批）会提示你去工序表里勾。
  · 选了部位、可这道工序的「按段」没打勾（老清单、手动加的检验批常见），
    模板·钢筋·混凝土·砌体这类在部位上干活的自动改成按段，报告里写明改了哪行；
    放线、验槽、验收这类照旧写在「日期（不分层）」那一列。

硬约束（和日志生成工具一致）：检验批名 ≤22 字、单日节点 ≤7 条、相邻空档 ≤30 天。
"""
USAGE_TAG = "日期生成器 使用说明（简单版）"


class _Hint(object):
    """写在输入框里的占位提示：聚焦清空，空着失焦再显示，不会被当成用户填的内容。"""

    def __init__(self, box, var, text):
        self.box, self.var, self.text = box, var, text
        self.showing = False
        box.bind("<FocusIn>", self._off, add="+")
        box.bind("<FocusOut>", self._on, add="+")
        self._on()

    def _on(self, _e=None):
        if not self.var.get().strip():
            self.showing = True
            self.var.set(self.text)
            self.box.configure(foreground=MUTED)

    def _off(self, _e=None):
        if self.var.get() == self.text:
            self.showing = False
            self.var.set("")
            self.box.configure(foreground=INK)

    def value(self):
        """占位文字不算内容：界面上看到提示、程序读到空串。"""
        text = self.var.get()
        return "" if text == self.text else text.strip()



def _tcl_str(value):
    """3.15 的 tkinter 有时把 Tcl 值包成对象（偶尔还是一元组），读回来要取它的 string。"""
    if isinstance(value, (tuple, list)) and len(value) == 1:
        value = value[0]
    return str(getattr(value, "string", value))


def _num(text, div, col):
    try:
        return int(str(text).strip() or 0)
    except ValueError:
        raise ValueError("%s 的「%s」要填数字，现在填的是「%s」；不分层就填 0，"
                         "节拍不确定就留空" % (div, col, text))


def bundle_dir():
    if getattr(sys, "frozen", False):
        return sys._MEIPASS
    return os.path.dirname(os.path.abspath(__file__))


def data_dir():
    if getattr(sys, "frozen", False):
        root = os.path.dirname(os.path.abspath(sys.executable))
    else:
        root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        root = os.path.join(root, "build", "gui_test")
    path = os.path.join(root, DATA_DIRNAME)
    if not os.path.isdir(path):
        os.makedirs(path)
    return path


def template_src():
    """内置模板的位置：打包后在解包目录，源码运行时在项目 参考 目录下。"""
    for cand in (os.path.join(bundle_dir(), TEMPLATE_NAME),
                 os.path.join(os.path.dirname(bundle_dir()), "参考", TEMPLATE_NAME)):
        if os.path.isfile(cand):
            return cand
    return None


def ensure_template(dirpath):
    """首次运行把内置模板释放到数据目录；已存在则不动，保留用户改过的清单。"""
    target = os.path.join(dirpath, TEMPLATE_NAME)
    src = template_src()
    if not os.path.isfile(target) and src:
        shutil.copyfile(src, target)
    return target


class App(object):
    def __init__(self, root):
        self.root = root
        root.title("日期生成器 · 填分部起始日期，自动排检验批日期")
        root.geometry("1150x800")
        root.minsize(1000, 700)
        self.dirpath = data_dir()
        self.part_path = os.path.join(self.dirpath, PART_LIB_NAME)
        self.part_lib = core.load_part_lib(self.part_path)
        core.set_part_lib(self.part_lib)
        self.template = tk.StringVar(value=ensure_template(self.dirpath))
        self.checklist = tk.StringVar(value=os.path.join(self.dirpath, CHECKLIST_NAME))
        self.stops = tk.StringVar(value="")
        self.enforce = tk.BooleanVar(value=True)
        self.rows = {}
        self.cur_div = None
        self.items = []
        self.stops_hint = None
        self._editing = None
        self._style()
        self._build()
        self._load_items()
        self.usage_path = self._write_usage()
        self._log("数据目录：%s（里面有%s，界面不写的说明都在里面）"
                  % (self.dirpath, USAGE_NAME))
        self._log("模板：%s" % self.template.get())

    def _write_usage(self):
        """把简短说明写到数据目录；内容跟本版不一致就重写，免得留下旧规则的说明。"""
        path = os.path.join(self.dirpath, USAGE_NAME)
        old = ""
        if os.path.isfile(path):
            try:
                with io.open(path, encoding="utf-8") as fh:
                    old = fh.read()
            except Exception:
                old = ""
        if old != USAGE_TEXT:
            with io.open(path, "w", encoding="utf-8") as fh:
                fh.write(USAGE_TEXT)
        return path

    # ------------------------------------------------------------ 外观
    def _style(self):
        st = ttk.Style()
        st.theme_use("clam")
        st.configure(".", background=BG, foreground=INK, font=(FONT, 10),
                     borderwidth=0, relief="flat")
        st.configure("TFrame", background=BG)
        st.configure("Card.TFrame", background=CARD, relief="solid", borderwidth=1)
        st.configure("TLabelframe", background=BG, borderwidth=0)
        st.configure("TLabelframe.Label", background=BG, foreground=MUTED,
                     font=(FONT, 9, "bold"))
        st.configure("TLabel", background=BG)
        st.configure("Card.TLabel", background=CARD, foreground=INK)
        st.configure("Muted.TLabel", background=CARD, foreground=MUTED, font=(FONT, 9))
        st.configure("Title.TLabel", background=CARD, foreground=INK, font=(FONT, 10, "bold"))
        st.configure("TEntry", fieldbackground=CARD, padding=5, relief="solid",
                     bordercolor=LINE)
        st.configure("TButton", background="#e9edf3", foreground=INK, padding=(10, 5),
                     relief="flat", font=(FONT, 9))
        st.map("TButton", background=[("active", "#dbe3ec")])
        st.configure("Go.TButton", background=ACCENT, foreground="#ffffff",
                     padding=(16, 7), font=(FONT, 10, "bold"))
        st.map("Go.TButton", background=[("active", ACCENT_DK)])
        st.configure("Treeview", background=CARD, fieldbackground=CARD, rowheight=27,
                     borderwidth=0, font=(FONT, 9))
        st.configure("Treeview.Heading", background=HEAD_BG, foreground=MUTED,
                     font=(FONT, 9, "bold"), relief="flat", padding=6)
        st.map("Treeview", background=[("selected", ACCENT)],
               foreground=[("selected", "#ffffff")])
        st.configure("TNotebook", background=BG, borderwidth=0)
        st.configure("TCheckbutton", background=BG)
        st.map("TCheckbutton", background=[("active", BG)])

    def _card(self, parent, title, row, column, columnspan=1, sticky="nsew"):
        box = ttk.Frame(parent, style="Card.TFrame", padding=10)
        box.grid(row=row, column=column, columnspan=columnspan, sticky=sticky,
                 padx=8, pady=(4, 6))
        if title:
            ttk.Label(box, text=title, style="Title.TLabel").grid(row=0, column=0,
                                                                  sticky="w", pady=(0, 6))
        body = ttk.Frame(box, style="Card.TFrame")
        body.grid(row=1, column=0, sticky="nsew")
        box.rowconfigure(1, weight=1)
        box.columnconfigure(0, weight=1)
        return body

    # ------------------------------------------------------------ 界面
    def _build(self):
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(2, weight=1)
        self.root.rowconfigure(4, weight=1)

        head = ttk.Frame(self.root)
        head.grid(row=0, column=0, sticky="ew", padx=8, pady=(8, 0))
        ttk.Label(head, text="日期生成器", font=(FONT, 15, "bold")).pack(side="left")

        top = self._card(self.root, "工程信息", 1, 0, columnspan=2, sticky="ew")
        top.columnconfigure(1, weight=1)
        ttk.Label(top, text="资料日期模板", style="Card.TLabel").grid(row=0, column=0,
                                                                     sticky="w")
        ttk.Entry(top, textvariable=self.template).grid(row=0, column=1, sticky="ew",
                                                        padx=8)
        ttk.Button(top, text="选择…", command=self._pick_template).grid(row=0, column=2)
        ttk.Label(top, text="停工期", style="Card.TLabel").grid(row=1, column=0,
                                                               sticky="w", pady=(6, 0))
        stopbox = ttk.Entry(top, textvariable=self.stops)
        stopbox.grid(row=1, column=1, sticky="ew", padx=8, pady=(6, 0))
        self.stops_hint = _Hint(stopbox, self.stops,
                                "停工期写法：2024-07-15~2024-07-20;2025-01-01~2025-02-28"
                                "（多段用分号，不填＝连续施工）")
        ttk.Checkbutton(top, text="校验分部先后逻辑", variable=self.enforce).grid(
            row=1, column=2, sticky="w", pady=(6, 0))

        left = self._card(self.root, "① 各分部起止日期（黄色＝还没填）", 2, 0)
        cols = ("分部", "起始日期(双击这里填)", "段数·部位(单击这里选)", "每段节拍(空=自动)")
        self.tree = self._grid_tree(left, cols, (140, 200, 96, 138), 0)
        self.tree.tag_configure("need", background=NEED_BG)
        self.tree.tag_configure("ok", background=OK_BG)
        bar = ttk.Frame(left, style="Card.TFrame")
        bar.grid(row=1, column=0, columnspan=2, sticky="w", pady=(8, 0))
        ttk.Button(bar, text="改成今天", command=lambda: self._set_start(
            dt.date.today().isoformat())).grid(row=0, column=0, padx=(0, 4))
        ttk.Button(bar, text="清空", command=lambda: self._set_start("")).grid(row=0,
                                                                              column=1)
        self._fill_rows()

        right = self._card(self.root, "② 工序（选中上面某个分部后在这里改）", 2, 1)
        pcols = ("参与", "施工节点", "天数", "按段", "前置顺延")
        self.ptree = self._grid_tree(right, pcols, (60, 250, 60, 60, 80), 0)
        self.ptree.tag_configure("off", foreground=MUTED)
        self.ptree.bind("<Button-1>", self._toggle_item)
        self.ptree.bind("<Double-1>", self._begin_item)
        self.ptree.bind("<Escape>", lambda e: self._close_edit())
        pbar = ttk.Frame(right, style="Card.TFrame")
        pbar.grid(row=1, column=0, columnspan=2, sticky="w", pady=(8, 0))
        for i, (txt, cmd) in enumerate((("添加检验批…", self._pick_items),
                                        ("删除选中行", self._del_item),
                                        ("上移", lambda: self._move_item(-1)),
                                        ("下移", lambda: self._move_item(1)),
                                        ("恢复默认工序", self._reset_items))):
            ttk.Button(pbar, text=txt, command=cmd).grid(row=0, column=i, padx=(0, 4))

        mid = self._card(self.root, "③ 排期预览（生成后台账就是这个结果）", 4, 0,
                         columnspan=2)
        vcols = ("分部", "最早", "最晚", "跨日历天", "节点数", "提示")
        self.vtree = self._grid_tree(mid, vcols, (140, 100, 100, 80, 60, 470), 0,
                                     height=6)
        self.vtree.tag_configure("warn", background=NEED_BG)

        acts = ttk.Frame(self.root)
        acts.grid(row=5, column=0, columnspan=2, sticky="ew", padx=8, pady=6)
        acts.columnconfigure(6, weight=1)
        for i, (txt, cmd, style) in enumerate((
                ("生成资料日期台账", self._generate, "Go.TButton"),
                ("打开台账", lambda: self._open(os.path.join(self.dirpath, LEDGER_NAME)), None),
                ("打开排期报告", lambda: self._open(
                    os.path.join(self.dirpath, REPORT_NAME)), None),
                ("打开使用说明", lambda: self._open(self.usage_path), None),
                ("打开数据目录", lambda: self._open(self.dirpath), None),
                ("导出工序清单…", self._export, None))):
            ttk.Button(acts, text=txt, command=cmd,
                       style=style or "TButton").grid(row=0, column=i, padx=(0, 6))
        ttk.Button(acts, text="导入工序清单…", command=self._import).grid(row=0, column=6,
                                                                         padx=(6, 0),
                                                                         sticky="e")

        logbox = ttk.LabelFrame(self.root, text="运行日志")
        logbox.grid(row=6, column=0, columnspan=2, sticky="nsew", padx=8, pady=(0, 8))
        self.root.rowconfigure(6, weight=1)
        self.root.columnconfigure(1, weight=1)
        self.log = tk.Text(logbox, height=7, wrap="word", font=(FONT, 9),
                           background=CARD, foreground=MUTED, relief="flat",
                           borderwidth=0)
        sbar = ttk.Scrollbar(logbox, command=self.log.yview)
        self.log.configure(yscrollcommand=sbar.set, state="disabled")
        self.log.pack(side="left", fill="both", expand=True)
        sbar.pack(side="right", fill="y")

    def _grid_tree(self, parent, cols, widths, row, height=10):
        tree = ttk.Treeview(parent, columns=cols, show="headings", height=height)
        for c, w in zip(cols, widths):
            tree.heading(c, text=c)
            tree.column(c, width=w, anchor="w" if w > 120 else "center", stretch=False)
        tree.grid(row=row, column=0, sticky="nsew")
        scroll = ttk.Scrollbar(parent, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=scroll.set)
        scroll.grid(row=row, column=1, sticky="ns")
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(row, weight=1)
        return tree

    # ------------------------------------------------------------ 分部表
    def _fill_rows(self):
        today = dt.date.today()
        for i, div in enumerate(DIV_ORDER):
            self.tree.insert("", "end", iid=div, text="")
            self.rows[div] = {"start": today.isoformat() if i == 0 else "",
                              "segments": str(DEFAULT_SEGMENTS.get(div, DEFAULT_SEGMENT_FALLBACK)),
                              "pitch": "", "seg_pick": []}
            self._show(div)
        self.tree.bind("<<TreeviewSelect>>", lambda e: self._select_div())
        self.tree.bind("<Double-1>", self._begin_div)
        self.tree.bind("<Button-1>", self._seg_click)
        self.tree.bind("<Return>", self._begin_div)
        self.tree.bind("<Escape>", lambda e: self._close_edit())

    def _seg_click(self, event):
        """单击「段数（部位）」那格＝弹窗自己勾选这次要排的部位。"""
        if _tcl_str(self.tree.identify_column(getattr(event, "x", 0))) != "#3":
            return
        sel = self.tree.selection()
        if sel:
            self._pick_segs(sel[0])
        return "break"

    def _show(self, div):
        r = self.rows[div]
        pick = r.get("seg_pick") or []
        seg_text = "%d·%s" % (len(pick), "+".join(pick)) if pick else r["segments"]
        self.tree.item(div, values=(div, r["start"], seg_text, r["pitch"]),
                       tags=("need",) if not r["start"] else ())

    def _begin_div(self, event):
        sel = self.tree.selection()
        if not sel:
            return
        col = _tcl_str(self.tree.identify_column(getattr(event, "x", 0)))
        self._edit(self.tree, sel[0], col if col in ("#2", "#3", "#4") else "#2",
                   {"#2": "start", "#3": "segments", "#4": "pitch"},
                   lambda d: self._show(d))

    def _set_start(self, text):
        sel = self.tree.selection()
        if sel:
            self.rows[sel[0]]["start"] = text
            self._show(sel[0])

    def _select_div(self):
        sel = self.tree.selection()
        if sel:
            self.cur_div = sel[0]
            self._fill_items()

    # ------------------------------------------------------------ 工序表
    def _load_items(self):
        try:
            self.items = core.preset_items(self.template.get())
        except Exception as exc:
            messagebox.showerror("模板读不了", "%s\n\n%s" % (exc, traceback.format_exc()))
            self.items = []

    def _fill_items(self):
        self.ptree.delete(*self.ptree.get_children())
        rows = [it for it in self.items if it["div"] == self.cur_div]
        for n, it in enumerate(rows):
            self.ptree.insert("", "end", iid=str(n),
                              values=("√" if it["join"] else "", it["name"],
                                      it["days"], "√" if it["roll"] else "",
                                      it["lag"] or ""),
                              tags=() if it["join"] else ("off",))
        if not rows:
            self.ptree.insert("", "end", values=("", "（这个分部默认没有工序，点「添加检验批…」）",
                                                 "", "", ""))

    def _item_at(self, iid):
        rows = [it for it in self.items if it["div"] == self.cur_div]
        try:
            return rows[int(iid)]
        except (ValueError, TypeError, IndexError):
            return None

    def _hit(self, event):
        iid = self.ptree.identify_row(getattr(event, "y", 0))
        col = _tcl_str(self.ptree.identify_column(getattr(event, "x", 0)))
        return (iid, col) if self._item_at(iid) else (None, col)

    def _toggle_item(self, event):
        """点「参与 / 按段」两格直接打勾或取消。"""
        iid, col = self._hit(event)
        if not iid or col not in ("#1", "#4"):
            return
        key = "join" if col == "#1" else "roll"
        it = self._item_at(iid)
        it[key] = not it.get(key)
        self._fill_items()
        self.ptree.selection_set(iid)

    def _begin_item(self, event):
        """双击改天数、前置顺延；自定义行的节点名也可以双击改。"""
        iid, col = self._hit(event)
        if not iid:
            return
        if col in ("#3", "#5"):
            self._edit(self.ptree, iid, col, {"#3": "days", "#5": "lag"},
                       lambda _i: self._fill_items())
        elif col == "#2" and self._item_at(iid).get("append"):
            self._edit(self.ptree, iid, col, {"#2": "name"},
                       lambda _i: self._fill_items())

    def _pick_items(self):
        """弹窗列出本分部在模板里的检验批，可多选加进工序表（已加过的标出来，重复加会跳过）。"""
        if not self.cur_div:
            messagebox.showinfo("提示", "先在左边选一个分部。")
            return
        div = self.cur_div
        try:
            info = core.read_template(self.template.get())[div]
            rows = info["rows"]
        except Exception as exc:
            messagebox.showerror("模板读不了", str(exc))
            return
        have = {i["row"] for i in self.items if i["div"] == div and i.get("row")}
        cand = [r for r in rows if r["row"] not in have]

        win = tk.Toplevel(self.root)
        win.title("%s：勾选要排的检验批（可多选）" % div)
        win.geometry("640x480")
        win.transient(self.root)
        box = ttk.Frame(win, style="Card.TFrame", padding=10)
        box.pack(fill="both", expand=True, padx=8, pady=8)
        box.rowconfigure(1, weight=1)
        box.columnconfigure(0, weight=1)

        key = tk.StringVar(value="")
        lst = tk.Listbox(box, selectmode="extended", exportselection=False,
                         font=(FONT, 9), activestyle="none", relief="flat",
                         background=CARD, foreground=INK, selectbackground=ACCENT,
                         selectforeground="#ffffff")
        scroll = ttk.Scrollbar(box, command=lst.yview)
        lst.configure(yscrollcommand=scroll.set)
        bar = ttk.Frame(box, style="Card.TFrame")
        bar.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        bar.columnconfigure(1, weight=1)
        ttk.Label(bar, text="筛选", style="Card.TLabel").grid(row=0, column=0)
        ttk.Entry(bar, textvariable=key).grid(row=0, column=1, sticky="ew", padx=6)
        ttk.Label(bar, style="Muted.TLabel",
                  text="%s 共 %d 个检验批，已加 %d 个"
                      % (div, len(rows), len(have))).grid(row=0, column=2)
        lst.grid(row=1, column=0, sticky="nsew")
        scroll.grid(row=1, column=1, sticky="ns")

        shown = []

        def refill(*_a):                     # trace 回调固定收 3 个参数，写成 1 个会报错、筛选失效
            word = key.get().strip()
            del shown[:]
            lst.delete(0, "end")
            for r in rows:
                if r["row"] in have:
                    continue
                line = "%s / %s / %s" % (r["sub"], r["item"], r["name"])
                if word and word not in line:
                    continue
                shown.append(r)
                lst.insert("end", line)

        def ok(_e=None):
            picked = [shown[i] for i in lst.curselection()]
            if not picked:
                win.destroy()
                return
            at = len(self.items)
            sel = self.ptree.selection()
            target = self._item_at(sel[0]) if sel else None
            if target is not None:
                at = self.items.index(target) + 1
            for r in picked:
                # 台账有部位列的分部，浇筑/模板/钢筋/砌体这类活儿默认按部位铺日期，
                # 不然从这儿加进来的检验批全挤在「日期（不分层）」，勾的部位一列都出不来
                roll = div in ROLL_DEFAULT_YES or (
                    bool(info["segments"])
                    and core.seg_work(core.aliases_of(r["item"], r["name"])))
                self.items.insert(at, {"div": div, "seq": 0, "sub": r["sub"],
                                       "item": r["item"], "name": r["name"],
                                       "row": r["row"], "join": True,
                                       "days": core.default_days(r["item"], r["name"]),
                                       "roll": roll, "lag": 0,
                                       "append": False})
                at += 1
            have.update(r["row"] for r in picked)
            self._renumber()
            self._fill_items()
            self._log("%s：加了 %d 个检验批，行序可用「上移/下移」调整" % (div, len(picked)))
            win.destroy()

        key.trace_add("write", refill)
        refill()
        btns = ttk.Frame(box, style="Card.TFrame")
        btns.grid(row=2, column=0, columnspan=2, sticky="ew", pady=(8, 0))
        ttk.Button(btns, text="添加到工序表", style="Go.TButton", command=ok).grid(
            row=0, column=0, padx=(0, 6))
        ttk.Button(btns, text="加一行自定义节点", command=lambda: self._custom_item()).grid(
            row=0, column=1, padx=(0, 6))
        ttk.Button(btns, text="关闭", command=win.destroy).grid(row=0, column=2)
        win.bind("<Return>", ok)
        win.bind("<Escape>", lambda e: win.destroy())

    def _pick_segs(self, div):
        """这次要排哪些部位：列表读部位库（模板已有列 + 按中文数字续的层 + 你自己加的部位），
        勾了按勾的排，段数＝勾选个数。库里没有的直接在这儿加，所有分部共用一份部位库。"""
        try:
            info = core.read_template(self.template.get())[div]
        except Exception as exc:
            messagebox.showerror("模板读不了", str(exc))
            return
        order = [s for s in core.seg_pool(div, info) if s not in FACADE_PARTS]
        if not order:
            messagebox.showinfo("提示", "这个分部的台账只有「日期（不分层）」一列，没有部位可选。")
            return
        try:
            n = _num(self.rows[div]["segments"], div, "段数")
        except ValueError:
            n = 0
        cur = self.rows[div].get("seg_pick") or order[:n]

        win = tk.Toplevel(self.root)
        win.title("%s：勾选这次要排的部位" % div)
        win.transient(self.root)
        box = ttk.Frame(win, style="Card.TFrame", padding=10)
        box.pack(fill="both", expand=True, padx=8, pady=8)
        box.columnconfigure(0, weight=1)
        box.rowconfigure(0, weight=1)
        state = {s: tk.BooleanVar(value=s in cur) for s in order}

        pane = ttk.Frame(box)
        pane.grid(row=0, column=0, sticky="nsew")
        cv = tk.Canvas(pane, width=400, height=300, highlightthickness=0, background=CARD)
        sbs = ttk.Scrollbar(pane, command=cv.yview)
        cv.configure(yscrollcommand=sbs.set)
        cv.pack(side="left", fill="both", expand=True)
        sbs.pack(side="right", fill="y")
        inner = ttk.Frame(cv, style="Card.TFrame")
        host = cv.create_window((0, 0), window=inner, anchor="nw")
        inner.bind("<Configure>", lambda e: cv.configure(scrollregion=inner.bbox("all")))
        cv.bind("<Configure>", lambda e: cv.itemconfigure(host, width=e.width))

        def add_row(i, s):
            ttk.Checkbutton(inner, text="%d  %s" % (i + 1, s), variable=state[s]).grid(
                row=i, column=0, sticky="w", pady=1)

        for i, s in enumerate(order):
            add_row(i, s)

        quick = tk.StringVar(value=str(len(cur)))
        new_seg = tk.StringVar(value="")

        def push_name(nm):
            """加进部位库并勾上——库是全工具共用的，下次换个分部也能勾。"""
            if not nm or nm in order or nm in FACADE_PARTS:
                return False
            self.part_lib.append(nm)
            core.set_part_lib(self.part_lib)
            core.save_part_lib(self.part_path, self.part_lib)
            order.append(nm)
            state[nm] = tk.BooleanVar(value=True)
            add_row(len(order) - 1, nm)
            return True

        def apply_quick(_e=None):
            try:
                k = int(quick.get().strip() or 0)
            except ValueError:
                return
            k = max(0, min(k, 99))
            while len(order) < k:                 # 取前 15 个而列表只到十二层 → 往库里续层
                nxt = core.next_seg_name(order[-1])
                if nxt is None or not push_name(nxt):
                    break
            for i, s in enumerate(order):
                state[s].set(i < k)
            quick.set(str(min(k, len(order))))

        def add_one(_e=None):
            nm = new_seg.get().strip()
            if len(nm) > 12:
                messagebox.showwarning("部位名太长", "部位名要写进台账列头，别超过 12 个字。",
                                       parent=win)
                return "break"
            if push_name(nm):
                new_seg.set("")
                quick.set(str(len(order)))
                self._log("部位库加了「%s」（%s 分部已勾上，所有分部共用，存在 %s）"
                          % (nm, div, PART_LIB_NAME))
            return "break"                       # 别顺带触发窗口上的「确定」

        bar = ttk.Frame(box, style="Card.TFrame")
        bar.grid(row=1, column=0, sticky="w", pady=(8, 0))
        ttk.Label(bar, text="取前").grid(row=0, column=0)
        ttk.Entry(bar, width=4, textvariable=quick).grid(row=0, column=1, padx=4)
        ttk.Label(bar, style="Muted.TLabel", text="个（第 1 个＝%s，超出的自动续进部位库）"
                  % order[0]).grid(row=0, column=2)
        ttk.Button(bar, text="按数字勾", command=apply_quick).grid(row=0, column=3, padx=(6, 0))

        lib = ttk.Frame(box, style="Card.TFrame")
        lib.grid(row=2, column=0, sticky="w", pady=(6, 0))
        ttk.Label(lib, text="新部位").grid(row=0, column=0)
        ent = ttk.Entry(lib, width=14, textvariable=new_seg)
        ent.grid(row=0, column=1, padx=4)
        ent.bind("<Return>", add_one)
        ttk.Button(lib, text="加入部位库并勾上", command=add_one).grid(row=0, column=2)
        ttk.Label(lib, style="Muted.TLabel",
                  text="部位库：自定义 %d 个（%s）" % (len(self.part_lib),
                        "、".join(self.part_lib[:6]) + ("…" if len(self.part_lib) > 6 else "")
                        if self.part_lib else "空")).grid(row=0, column=3, padx=(8, 0))
        tip = ["模板台账只到第 %d 列，后面这些勾上会在生成时补列" % len(info["segments"])
               if len(order) > len(info["segments"]) else None,
               "勾选的地下各层按「先下后上」排（地下三层→地下二层→地下一层）"
               if div == "地基与基础" else None,
               "外墙、幕墙这类外立面工序自动按东南西北四列出日期，不用在这儿勾"]
        ttk.Label(box, style="Muted.TLabel",
                  text="；".join(t for t in tip if t)).grid(row=3, column=0, sticky="w",
                                                            pady=(6, 0))

        def ok(_e=None):
            picked = [s for s in order if state[s].get()]
            self.rows[div]["seg_pick"] = picked
            self.rows[div]["segments"] = str(len(picked))
            self._show(div)
            if picked:
                self._log("%s：这次排 %d 个部位（%s）" % (div, len(picked), "、".join(picked)))
            else:
                self._log("%s：一个部位都没勾——勾了「按段」的那些工序就没有落点，日期会是空的；"
                          "要不分层排的行请把「按段」取消" % div)
            win.destroy()

        btns = ttk.Frame(box, style="Card.TFrame")
        btns.grid(row=4, column=0, sticky="ew", pady=(10, 0))
        ttk.Button(btns, text="确定", style="Go.TButton", command=ok).grid(row=0, column=0, padx=(0, 6))
        ttk.Button(btns, text="取消", command=win.destroy).grid(row=0, column=1)
        win.bind("<Return>", ok)
        win.bind("<Escape>", lambda e: win.destroy())
        try:
            win.grab_set()
        except tk.TclError:
            pass

    def _custom_item(self):
        self.items.append({"div": self.cur_div, "seq": 999, "sub": "自定义",
                           "item": "自定义", "name": "新节点（改名）", "row": None,
                           "join": True, "days": 1, "roll": False, "lag": 0,
                           "append": True})
        self._renumber()
        self._fill_items()
        kids = self.ptree.get_children()
        if kids:
            self.ptree.selection_set(kids[-1])
        self._log("%s：加了一行自定义节点，双击「施工节点」那格改名字" % self.cur_div)

    def _del_item(self):
        sel = self.ptree.selection()
        it = self._item_at(sel[0]) if sel else None
        if not it:
            messagebox.showinfo("提示", "先选中要删除的那一行工序。")
            return
        self.items.remove(it)
        self._renumber()
        self._fill_items()

    def _move_item(self, step):
        sel = self.ptree.selection()
        it = self._item_at(sel[0]) if sel else None
        if not it:
            return
        rows = [x for x in self.items if x["div"] == self.cur_div]
        i = rows.index(it)
        if not 0 <= i + step < len(rows):
            return
        a, b = self.items.index(it), self.items.index(rows[i + step])
        self.items[a], self.items[b] = self.items[b], self.items[a]
        self._renumber()
        self._fill_items()
        self.ptree.selection_set(str(i + step))

    def _reset_items(self):
        if not messagebox.askyesno("确认", "把「%s」的工序恢复成默认那一套？"
                                   % (self.cur_div or "全部")):
            return
        self.items = [x for x in self.items if x["div"] != self.cur_div] + \
            [x for x in core.preset_items(self.template.get()) if x["div"] == self.cur_div]
        self._renumber()
        self._fill_items()

    def _renumber(self):
        for div in DIV_ORDER:
            rows = [x for x in self.items if x["div"] == div]
            for n, x in enumerate(rows, start=1):
                x["seq"] = n

    # ------------------------------------------------------------ 单元格编辑
    def _edit(self, tree, iid, col, keymap, done):
        self._close_edit()
        box = tree.bbox(iid, col)
        if not box:
            return
        x, y, w, h = [int(v) for v in box]
        key = keymap[col]
        owner = self.rows.get(iid) if tree is self.tree else self._item_at(iid)
        if owner is None:
            return
        var = tk.StringVar(value=str(owner.get(key, "")))
        entry = ttk.Entry(tree, textvariable=var, justify="center")
        entry.place(x=x, y=y, width=w, height=h)
        entry.focus_set()
        entry.select_range(0, "end")
        self._editing = (entry, tree, iid, key, var, done)
        entry.bind("<Return>", lambda e: self._commit_edit())
        entry.bind("<FocusOut>", lambda e: self._commit_edit())
        entry.bind("<Escape>", lambda e: self._close_edit())

    def _commit_edit(self):
        ed = self._editing
        if ed is None:
            return
        entry, tree, iid, key, var, done = ed
        owner = self.rows.get(iid) if tree is self.tree else self._item_at(iid)
        self._editing = None
        entry.destroy()
        if owner is None:
            return
        text = var.get().strip()
        if key in ("days", "lag"):
            owner[key] = _num(text, self.cur_div or "",
                              "天数" if key == "days" else "前置顺延")
        elif key == "name":
            if not text:
                messagebox.showinfo("提示", "节点名字不能清空。")
                return
            owner[key] = text
        else:
            owner[key] = text
        done(iid)

    def _close_edit(self):
        ed = self._editing
        if ed is not None:
            ed[0].destroy()
            self._editing = None

    def _stops_text(self):
        return self.stops_hint.value() if self.stops_hint else self.stops.get().strip()

    # ------------------------------------------------------------ 参数
    def _params(self):
        params = {}
        for div in DIV_ORDER:
            r = self.rows[div]
            start, end = core.parse_span(r["start"])
            seg = _num(r["segments"], div, "段数")
            pitch = _num(r["pitch"], div, "每段节拍")
            if not start and not seg:
                continue
            params[div] = {"start": start, "end": end, "segments": seg, "pitch": pitch,
                           "seg_pick": list(r.get("seg_pick") or [])}
        return params

    # ------------------------------------------------------------ 动作
    def _log(self, *lines):
        self.log.configure(state="normal")
        for line in lines:
            self.log.insert("end", str(line) + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    def _pick_template(self):
        path = filedialog.askopenfilename(title="选择资料日期模板",
                                          filetypes=[("Excel", "*.xlsx")],
                                          initialdir=os.path.dirname(self.template.get()))
        if not path:
            return
        self.template.set(path)
        self._load_items()
        self._fill_items()
        self._log("模板：%s（工序表已按新模板重新取默认）" % path)

    def _open(self, path):
        if os.path.isfile(path) or os.path.isdir(path):
            os.startfile(path)
        else:
            messagebox.showinfo("提示", "还没有这个文件：%s" % path)

    def _export(self):
        path = filedialog.asksaveasfilename(title="导出工序清单", defaultextension=".xlsx",
                                            initialdir=self.dirpath,
                                            initialfile=CHECKLIST_NAME,
                                            filetypes=[("Excel", "*.xlsx")])
        if not path:
            return
        try:
            core.build_checklist(self.template.get(), path, self.items)
            core.write_params(path, self._params(), self._stops_text())
        except Exception as exc:
            messagebox.showerror("导出失败", str(exc))
            return
        self.checklist.set(path)
        self._log("工序清单已导出：%s（改完可用「导入工序清单」读回来）" % path)
        self._open(path)

    def _import(self):
        path = filedialog.askopenfilename(title="导入工序清单",
                                          filetypes=[("Excel", "*.xlsx")],
                                          initialdir=self.dirpath)
        if not path:
            return
        try:
            params, items = core.read_checklist(path)
        except Exception as exc:
            messagebox.showerror("导入失败", str(exc))
            return
        joined = [i for i in items if i.get("join")]
        try:
            fixed, unmatched = core.reconcile_rows(joined, self.template.get())
        except Exception:
            fixed, unmatched = [], []
        self.items = joined
        for div, p in params.items():
            if div in self.rows and (p.get("start") or p.get("segments")):
                self.rows[div] = {"start": p["start"].isoformat() if p.get("start") else "",
                                  "segments": str(p.get("segments") or 0),
                                  "pitch": str(p.get("pitch") or ""),
                                  "seg_pick": list(p.get("seg_pick") or [])}
                self._show(div)
        self._renumber()
        self._fill_items()
        self.checklist.set(path)
        self._log("已导入 %s：%d 行工序（参与填「否」的 %d 行没进来，要用就在 Excel 里改回「是」再导入）"
                  % (os.path.basename(path), len(joined), len(items) - len(joined)))
        if fixed:
            self._log("模板行号已按名称回正 %d 行：%s"
                      % (len(fixed), "、".join("%s %s→%s" % (n, a, b) for n, a, b in fixed[:6])
                         + ("…" if len(fixed) > 6 else "")))
        if unmatched:
            names = "、".join(n for n, _r in unmatched[:8])
            more = "…" if len(unmatched) > 8 else ""
            self._log("有 %d 行对不上现在的模板（%s%s）——模板多半被改过，建议重新导出一份清单再填"
                      % (len(unmatched), names, more))

    def _generate(self):
        self._commit_edit()
        try:
            params = self._params()
        except ValueError as exc:
            messagebox.showerror("日期填错了", str(exc))
            return
        if not params:
            messagebox.showwarning("提示", "至少给一个分部填起始日期。")
            return
        joined = [i for i in self.items if i.get("join")]
        if not joined:
            messagebox.showwarning("提示", "工序表里一行都没勾「参与」。")
            return
        try:
            stops = core.parse_ranges(self._stops_text())
            sch = core.Scheduler(self.template.get(), params, joined,
                                 stops, enforce_order=self.enforce.get()).run()
            ledger = os.path.join(self.dirpath, LEDGER_NAME)
            written, appended = core.write_ledger(self.template.get(), ledger, sch)
            report = os.path.join(self.dirpath, REPORT_NAME)
            text = core.write_report(sch, report,
                                     ["模板：%s" % self.template.get(),
                                      "停工期：%s" % (self._stops_text() or "无"),
                                      "工序：%d 行（界面内置）" % len(joined)])
        except ValueError as exc:
            messagebox.showerror("填法不对", str(exc))
            self._log("生成失败：%s" % exc)
            return
        except Exception as exc:
            messagebox.showerror("生成失败", "%s\n\n%s" % (exc, traceback.format_exc()))
            self._log("生成失败：%s" % exc)
            return
        self._fill_preview(sch)
        self._log(text)
        for div in params:
            if div not in sch.span:
                self._log("%s：填了起始日期但一个节点都没排——"
                          "这个分部在工序表里没有勾上的行，点「添加检验批…」补几行。" % div)
        self._log("已写出：%s（日期格 %d 个，追加节点 %d 个）" % (ledger, written, appended))
        self._log("下一步：把 %s 交给《施工日志生成器》第一步。" % ledger)
        if sch.errors:
            messagebox.showwarning("有 %d 条错误" % len(sch.errors),
                                   "\n".join(sch.errors[:12]))
        else:
            self._open(ledger)

    def _fill_preview(self, sch):
        self.vtree.delete(*self.vtree.get_children())
        notes = {}
        for n in sch.notes:
            notes.setdefault(str(n).split("：")[0], []).append(str(n))
        for div in DIV_ORDER:
            if div not in sch.span:
                continue
            a, b = sch.span[div]
            n = sum(1 for k in sch.dates if k[0] == div)
            tip = notes.get(div, [])
            self.vtree.insert("", "end",
                              values=(div, a, b, (b - a).days + 1, n,
                                      "；".join(t[:40] for t in tip[:2]) or ""),
                              tags=("warn",) if tip else ())
        days = sorted(sch.dates.values())
        if days:
            self.vtree.insert("", "end",
                              values=("合计", days[0], days[-1],
                                      (days[-1] - days[0]).days + 1, len(sch.dates),
                                      "错误 %d 条，提示 %d 条" % (len(sch.errors),
                                                                len(sch.notes))))


def selftest():
    """命令行自检：不弹窗，跑一遍 内置工序 → 排期 → 出台账，用来验证单文件里的内置环境。

    失败只写 %TEMP%\日期生成器自检结果.txt 并以非零码退出；windowed 打包下
    抛异常会弹「Unhandled exception」窗口，不该出现在自检里。
    """
    import tempfile
    out = os.path.join(tempfile.gettempdir(), "日期生成器自检结果.txt")
    try:
        res = _selftest_body(tempfile)
    except Exception as exc:
        detail = "自检失败：%s\n%s" % (exc, traceback.format_exc())
        with io.open(out, "w", encoding="utf-8") as fh:
            fh.write(detail + "\n")
        print(detail)
        sys.exit(1)
    with io.open(out, "w", encoding="utf-8") as fh:
        fh.write(res + "\n")
    print(res)


def _selftest_body(tempfile):
    work = tempfile.mkdtemp(prefix="日期生成器自检_")
    d = os.path.join(work, DATA_DIRNAME)
    os.makedirs(d)
    tpl = template_src() or ensure_template(d)
    tinfo = core.read_template(tpl)
    items = core.preset_items(tpl)
    # 用户工序里还有防雷引下线、等电位、外墙饰面砖，一并勾上跟着验
    for div, row in (("建筑电气", 64), ("建筑电气", 65), ("建筑装饰装修", 29)):
        r = next(x for x in tinfo[div]["rows"] if x["row"] == row)
        items.append({"div": div, "seq": 99, "sub": r["sub"], "item": r["item"],
                      "name": r["name"], "row": row, "join": True,
                      "days": core.default_days(r["item"], r["name"]),
                      "roll": True, "lag": 0, "append": False})
    params = {div: {"start": None, "end": None, "segments": 0, "pitch": 0}
              for div in DIV_ORDER}
    params["地基与基础"] = {"start": dt.date(2024, 3, 1), "end": None, "segments": 3, "pitch": 5}
    params["主体结构"] = {"start": dt.date(2024, 4, 10), "end": dt.date(2024, 6, 20),
                          "segments": 2, "pitch": 0}
    params["建筑电气"] = {"start": dt.date(2024, 4, 12), "end": None, "segments": 2, "pitch": 7}
    stops = core.parse_ranges("2024-07-15~2024-07-20")
    sch = core.Scheduler(tpl, params, items, stops).run()
    ledger = os.path.join(d, LEDGER_NAME)
    written, appended = core.write_ledger(tpl, ledger, sch)
    core.write_report(sch, os.path.join(d, REPORT_NAME), ["自检"])

    s0, s1 = sch.span["主体结构"]
    if (dt.date(2024, 6, 20) - s1).days > 5:
        raise AssertionError("起止摊开失效：主体结构 %s→%s，没铺到 2024-06-20" % (s0, s1))
    pour = {k[2]: v for k, v in sch.dates.items() if k[0] == "主体结构" and k[1] == 11}
    m_reb = {k[2]: v for k, v in sch.dates.items() if k[0] == "主体结构" and k[1] == 8}
    b_pour = {k[2]: v for k, v in sch.dates.items() if k[0] == "地基与基础" and k[1] == 112}
    if not pour or not b_pour:
        raise AssertionError("没排出浇筑日期：主体 %s 基础 %s" % (pour, b_pour))
    conduit = {k[2]: v for k, v in sch.dates.items() if k[0] == "建筑电气" and k[1] == 6}
    equip = {k[2]: v for k, v in sch.dates.items() if k[0] == "建筑电气" and k[1] == 65}
    if not conduit or not equip:
        raise AssertionError("没排出导管敷设/等电位日期：%s %s" % (conduit, equip))
    for nm, got in (("导管敷设", conduit), ("等电位", equip)):
        for seg, c in sorted(got.items(), key=str):
            if seg in m_reb and c != m_reb[seg]:
                raise AssertionError("%s %s 段 %s ≠ 该层模板/钢筋报验 %s" % (nm, seg, c, m_reb[seg]))
    first_pour = min([d for s, d in b_pour.items() if s != "垫层"] or list(b_pour.values()))
    ground = {k[2]: v for k, v in sch.dates.items() if k[0] == "建筑电气" and k[1] in (13, 64)}
    if sorted({k[1] for k in sch.dates if k[0] == "建筑电气" and k[1] in (13, 64)}) != [13, 64]:
        raise AssertionError("接地装置/防雷引下线没排出日期：%s" % sorted(ground))
    for row, nm in ((13, "接地装置安装"), (64, "防雷引下线及接闪器安装")):
        got = {k[2]: v for k, v in sch.dates.items() if k[0] == "建筑电气" and k[1] == row}
        if list(got) != [None] or got[None] != first_pour:
            raise AssertionError("%s 该不分层落在基础浇筑 %s 同一天，排成 %s" % (nm, first_pour, got))
    base = {(k[1], k[2]) for k in sch.dates if k[0] == "地基与基础"}
    if (104, "垫层") in base or (109, "垫层") in base:
        raise AssertionError("垫层段还写了钢筋/模板")
    if ("基础梁柱" not in [s for (div, _k, s) in sch.dates if div == "地基与基础"]):
        raise AssertionError("段数 3 没排出基础梁柱")
    cal = core.Calendar(stops)
    for div, form, reb, conc in (("地基与基础", 104, 109, 112), ("主体结构", 3, 8, 11)):
        f = {k[2]: v for k, v in sch.dates.items() if k[0] == div and k[1] == form}
        r = {k[2]: v for k, v in sch.dates.items() if k[0] == div and k[1] == reb}
        c = {k[2]: v for k, v in sch.dates.items() if k[0] == div and k[1] == conc}
        if not r or not c or not f:
            raise AssertionError("%s 模板/钢筋/浇筑没排全：%s %s %s" % (div, f, r, c))
        for seg in r:
            want = cal.back_out(c[seg] - dt.timedelta(days=1)) if seg in c else None
            if want and r[seg] != want:
                raise AssertionError("%s %s 段钢筋 %s ≠ 浇筑 %s 前一天" % (div, seg, r[seg], c[seg]))
            if seg in c and f[seg] != r[seg]:
                raise AssertionError("%s %s 段模板与钢筋报验不同一天" % (div, seg))
    if s1 > dt.date(2024, 6, 20):
        raise AssertionError("起止区间没当硬上限：主体结构排到 %s，晚于你填的 2024-06-20" % s1)
    if [k for k in sch.dates if k[1] in (113, 16)]:
        raise AssertionError("现浇结构默认不该排日期")
    mur = {k[2]: v for k, v in sch.dates.items() if k[0] == "主体结构" and k[1] == 24}
    gzz = {k[2]: v for k, v in sch.dates.items() if k[0] == "主体结构" and k[1] == 25}
    if not gzz or any(gzz[s] != cal.add(mur[s], 1) for s in gzz if s in mur):
        raise AssertionError("构造柱浇筑没按填充墙砌体+1 天：%s %s" % (mur, gzz))

    p2 = dict(params["地基与基础"])
    p2["segments"] = 2
    p2["pitch"] = 5
    sch2 = core.Scheduler(tpl, dict(params, **{"地基与基础": p2}), items, stops).run()
    got2 = {k[1] for k in sch2.dates if k[0] == "地基与基础"}
    if not {104, 109, 112} <= got2:
        raise AssertionError("段数 2（垫层+基础）时模板/钢筋/混凝土还是没日期：%s" % sorted(got2))
    seg2 = {k[2] for k in sch2.dates if k[0] == "地基与基础" and k[1] in (104, 109)}
    if seg2 != {"基础"}:
        raise AssertionError("段数 2 时模板/钢筋该落在「基础」段：%s" % sorted(seg2))
    pour2 = {k[2] for k in sch2.dates if k[0] == "地基与基础" and k[1] == 112}
    if pour2 != {"垫层", "基础"}:
        raise AssertionError("垫层、基础的日期该填在「混凝土施工」那一行：%s" % sorted(pour2))
    if 17 in {k[1] for k in sch.dates if k[0] == "地基与基础"}:
        raise AssertionError("默认工序不该有「无筋扩展基础」（默认是钢筋混凝土扩展基础）")
    p3 = dict(params["地基与基础"])
    p3["seg_pick"] = ["垫层", "基础"]
    p3["segments"] = 2
    sch3 = core.Scheduler(tpl, dict(params, **{"地基与基础": p3}), items, stops).run()
    d2 = {k: v for k, v in sch2.dates.items() if k[0] == "地基与基础"}
    d3 = {k: v for k, v in sch3.dates.items() if k[0] == "地基与基础"}
    if d2 != d3:
        raise AssertionError("勾选部位（垫层+基础）和段数取前 2 个排出的结果不一致：%s %s" % (d2, d3))

    import openpyxl  # noqa: F811  台账裁剪：留下来的行必须都有日期

    def _check_ledger(path, want_heads=None):
        wb2 = openpyxl.load_workbook(path)
        for div, info in tinfo.items():
            ws = wb2[info["sheet"]]
            empty = [ws.cell(row=r, column=4).value for r in range(3, ws.max_row + 1)
                     if not any(isinstance(ws.cell(row=r, column=c).value, dt.date)
                                for c in range(info["date_col"], ws.max_column + 1))]
            if empty:
                raise AssertionError("台账里还留着 %d 行没日期的（%s：%s）"
                                     % (len(empty), div, empty[:3]))
            # 打开就得停在第一行数据上：模板的冻结在第 125 行、选区在 B138，裁剪后不复位会一片空行
            if ws.freeze_panes != "A3":
                raise AssertionError("%s 打开时不在首行：冻结窗格还是 %s" % (div, ws.freeze_panes))
            sel = [s.activeCell for s in ws.sheet_view.selection]
            if any(v != "A3" for v in sel) or str(ws.sheet_view.topLeftCell or "A1") != "A1":
                raise AssertionError("%s 打开时光标停在 %s（左上 %s）" % (div, sel, ws.sheet_view.topLeftCell))
            ref = str(ws.auto_filter.ref or "")
            row_no = int("".join(ch for ch in ref.split(":")[-1] if ch.isdigit()) or 0)
            if ref and row_no > ws.max_row:
                raise AssertionError("%s 筛选区还写着 %s，超出留下的 %d 行" % (div, ref, ws.max_row))
        for div, names in (want_heads or {}).items():
            info = tinfo[div]
            ws = wb2[info["sheet"]]
            heads = [ws.cell(row=2, column=c).value
                     for c in range(info["date_col"], ws.max_column + 1)]
            miss = [n for n in names if n not in heads]
            if miss:
                raise AssertionError("%s 台账列头缺 %s：%s" % (div, miss, heads))
        return wb2

    # 第 6 轮第 1 条：勾了垫层却没有能做垫层混凝土的行 → 自动补「混凝土施工」，垫层列不能静默消失
    no112 = [it for it in items if it.get("row") != 112]
    pn = dict(params["地基与基础"])
    pn.update({"seg_pick": ["垫层", "基础"], "segments": 2})
    sch7 = core.Scheduler(tpl, dict(params, **{"地基与基础": pn}), no112, stops).run()
    c7 = {k[2]: v for k, v in sch7.dates.items() if k[0] == "地基与基础" and k[1] == 112}
    if not {"垫层", "基础"} <= set(c7):
        raise AssertionError("没有混凝土施工行时，没自动补出垫层日期：%s" % sorted(c7))
    if c7["垫层"] > c7["基础"]:
        raise AssertionError("自动补的垫层排到基础之后了：%s" % c7)
    if not [n for n in sch7.notes if "自动补上「混凝土施工」" in str(n)]:
        raise AssertionError("自动补工序没在报告里写明：%s" % [str(n) for n in sch7.notes][:4])
    led7 = os.path.join(d, "自检台账_垫层补工序.xlsx")
    core.write_ledger(tpl, led7, sch7)
    _check_ledger(led7, {"地基与基础": ["垫层", "基础"]})

    # 第 6 轮第 2 条：部位库——层数自定义、全工具共用、弹窗里能直接往里加
    if (core.next_seg_name("十二层"), core.next_seg_name("地下五层"),
            core.next_seg_name("垫层")) != ("十三层", "地下六层", None):
        raise AssertionError("层名续档不对：十二层／地下五层／垫层 应得 十三层／地下六层／None")
    core.set_part_lib(["十三层", "后浇带"])
    try:
        pool8 = core.seg_pool("主体结构", tinfo["主体结构"])
        if not {"十三层", "后浇带"} <= set(pool8):
            raise AssertionError("部位库里的名字没进可选部位池：%s" % pool8[-6:])
        pm = dict(params["主体结构"])
        pm.update({"seg_pick": ["一层", "十三层"], "segments": 2, "end": None})
        sch8 = core.Scheduler(tpl, dict(params, **{"主体结构": pm}), items, stops).run()
        c8 = {k[2]: v for k, v in sch8.dates.items() if k[0] == "主体结构" and k[1] == 11}
        if "十三层" not in c8:
            raise AssertionError("部位库里的「十三层」没排出混凝土浇筑日期：%s" % sorted(c8))
        led8 = os.path.join(d, "自检台账_部位库.xlsx")
        core.write_ledger(tpl, led8, sch8)
        _check_ledger(led8, {"主体结构": ["一层", "十三层"]})
    finally:
        core.set_part_lib([])

    # 第 7 轮第 1 条：部位库里新加的部位要能识别到资料日期（用户：勾了渠底、水渠两侧、二十层，
    # 生成的台账却没有部位列）。工序是「添加检验批」选的无筋扩展基础，老口径没勾「按段」。
    if not core.seg_work(core.aliases_of("无筋扩展基础", "混凝土施工")):
        raise AssertionError("混凝土施工没被认成「在部位上干的活」，加的部位还是落不了地")
    if core.seg_work(core.aliases_of("地基", "工程定位放线")):
        raise AssertionError("放线这类不分段的工序被当成按段工序了")
    core.set_part_lib(["机房层", "屋面层", "渠底", "水渠两侧", "二十层"])
    try:
        by9 = {r["row"]: r for r in tinfo["地基与基础"]["rows"]}
        it9 = [it for it in items if it["div"] != "地基与基础"]
        for i, rw in enumerate((3, 81, 97, 101, 88)):
            r = by9[rw]
            it9.append({"div": "地基与基础", "seq": i + 1, "sub": r["sub"], "item": r["item"],
                        "name": r["name"], "row": rw, "join": True,
                        "days": core.default_days(r["item"], r["name"]), "roll": False,
                        "lag": 0})
        pick9 = ["渠底", "水渠两侧", "二十层"]
        p9 = dict(params["地基与基础"])
        p9.update({"seg_pick": pick9, "segments": 3, "end": None})
        sch9 = core.Scheduler(tpl, dict(params, **{"地基与基础": p9}), it9, stops).run()
        c9 = {k[2]: v for k, v in sch9.dates.items()
              if k[0] == "地基与基础" and k[1] == 101}
        if set(c9) != set(pick9):
            raise AssertionError("勾的自定义部位没排出混凝土浇筑日期：%s" % sorted(c9))
        if set(it["row"] for it in it9 if it["div"] == "地基与基础" and it["roll"]) != {97, 101}:
            raise AssertionError("选了部位却没把「按段」补上：%s"
                                 % [(it["name"], it["roll"]) for it in it9
                                    if it["div"] == "地基与基础"])
        if not [n for n in sch9.notes if "没勾「按段」" in str(n)]:
            raise AssertionError("改了按段却没在报告里写明：%s" % [str(n) for n in sch9.notes][:4])
        led9 = os.path.join(d, "自检台账_自定义部位.xlsx")
        core.write_ledger(tpl, led9, sch9)
        _check_ledger(led9, {"地基与基础": pick9})
    finally:
        core.set_part_lib([])
    # 第 3、4、5 条：地下各层先下后上、主体加层自动补列、外立面按东南西北四列
    p6 = dict(params["地基与基础"])
    p6["segments"] = 6
    m6 = dict(params["主体结构"])
    m6.update({"segments": 9, "end": None})
    z6 = dict(params["建筑装饰装修"])
    z6.update({"start": dt.date(2024, 6, 25), "segments": 0, "pitch": 0})
    sch6 = core.Scheduler(tpl, dict(params, **{"地基与基础": p6, "主体结构": m6,
                                                "建筑装饰装修": z6}), items, stops).run()
    conc6 = {k[2]: v for k, v in sch6.dates.items() if k[0] == "地基与基础" and k[1] == 112}
    deep = ["地下三层", "地下二层", "地下一层"]
    if [s for s in deep if s not in conc6]:
        raise AssertionError("段数 6 没排出地下各层浇筑：%s" % sorted(conc6))
    if sorted(deep, key=lambda s: conc6[s]) != deep:
        raise AssertionError("地下各层没按先下后上排（越深越早）：%s" % conc6)
    seg6 = {k[2] for k in sch6.dates if k[0] == "主体结构" and k[1] == 11}
    if not {"八层", "九层"} <= seg6:
        raise AssertionError("主体段数 9 没续到八层/九层：%s" % sorted(seg6))
    fac6 = {k[2]: v for k, v in sch6.dates.items() if k[0] == "建筑装饰装修" and k[1] == 29}
    if not {"东立面", "南立面", "西立面", "北立面"} <= set(fac6):
        raise AssertionError("外墙饰面砖没按东南西北四立面排：%s" % sorted(fac6))
    if [s for s in fac6 if s not in FACADE_PARTS]:
        raise AssertionError("外立面工序不该再按楼层分：%s" % sorted(fac6))
    led6 = os.path.join(d, "自检台账_加层.xlsx")
    core.write_ledger(tpl, led6, sch6)
    _check_ledger(led6, {"主体结构": ["八层", "九层"],
                         "建筑装饰装修": ["东立面", "南立面", "西立面", "北立面"]})

    # 第 1 条：部位不连续（只用模板第 3 段）时，有日期的行不能被删掉
    p1 = dict(params["地基与基础"])
    p1.update({"seg_pick": ["基础梁柱"], "segments": 1})
    sch1 = core.Scheduler(tpl, dict(params, **{"地基与基础": p1}), items, stops).run()
    only1 = {k[2]: v for k, v in sch1.dates.items() if k[0] == "地基与基础" and k[1] in (104, 109, 112)}
    if not only1 or set(only1) != {"基础梁柱"}:
        raise AssertionError("只勾「基础梁柱」时模板/钢筋/混凝土没日期：%s" % only1)
    led1 = os.path.join(d, "自检台账_单部位.xlsx")
    core.write_ledger(tpl, led1, sch1)
    _check_ledger(led1, {"地基与基础": ["基础梁柱"]})
    _check_ledger(ledger)

    import tkinter  # noqa: F401  确认打包带了 tk，界面才起得来
    probe = tkinter.Tk()
    probe.attributes("-alpha", 0)
    ui = App(probe)
    probe.update()
    names = [_tcl_str(c) for c in ui.tree.cget("columns")]
    if names != ["分部", "起始日期(双击这里填)", "段数·部位(单击这里选)", "每段节拍(空=自动)"]:
        raise AssertionError("分部表列不对：%s" % names)
    if _tcl_str(ui.tree.cget("show")) != "headings":
        raise AssertionError("分部那一列没并进数据列，表头会对不上格子")
    if "need" not in [_tcl_str(t) for t in ui.tree.item("屋面", "tags")]:
        raise AssertionError("没填日期的行没标黄")
    ui.tree.selection_set("建筑电气")
    ui._select_div()
    pcols = [_tcl_str(c) for c in ui.ptree.cget("columns")]
    if pcols != ["参与", "施工节点", "天数", "按段", "前置顺延"]:
        raise AssertionError("工序表列不对：%s" % pcols)
    if len(ui.ptree.get_children()) != 7:
        raise AssertionError("建筑电气默认工序行数不对：%d" % len(ui.ptree.get_children()))
    seg_def = {div: ui.rows[div]["segments"]
               for div in ("地基与基础", "主体结构", "屋面", "建筑装饰装修", "建筑电气")}
    if seg_def != {"地基与基础": "3", "主体结构": "3", "屋面": "0",
                   "建筑装饰装修": "0", "建筑电气": "0"}:
        raise AssertionError("分部默认段数不对（基础、主体 3 段，其余默认不分层）：%s" % seg_def)

    def _descend(w, cls):
        found = [c for c in w.winfo_children() if isinstance(c, cls)]
        for c in w.winfo_children():
            found += _descend(c, cls)
        return found

    ui._pick_items()
    wins = [w for w in ui.root.winfo_children()
            if isinstance(w, tk.Toplevel) and "检验批" in _tcl_str(w.title())]
    if not wins:
        raise AssertionError("添加检验批的弹窗没开出来：%s" % [w.title() for w in ui.root.winfo_children()])
    lst = _descend(wins[-1], tkinter.Listbox)[0]
    total = lst.size()
    _descend(wins[-1], ttk.Entry)[0].insert(0, "电缆")
    left = lst.size()
    if not (0 < left < total):
        raise AssertionError("筛选框输了「电缆」没缩小列表：%d → %d" % (total, left))
    wins[-1].destroy()
    if not os.path.isfile(ui.usage_path):
        raise AssertionError("数据目录里没生成使用说明：%s" % ui.usage_path)
    if ui.stops_hint.value():
        raise AssertionError("停工期占位提示被当成了内容：%r" % ui.stops_hint.value())
    import collections
    info = core.read_template(ui.template.get())["主体结构"]
    cnt = collections.Counter((r["sub"], r["item"], r["name"]) for r in info["rows"])
    by_row = {r["row"]: r for r in info["rows"]}
    tgt = next(r for r in info["rows"] if r["row"] > 3
               and cnt[(r["sub"], r["item"], r["name"])] == 1
               and r["name"] != by_row[r["row"] - 1]["name"])
    back = [{"div": "主体结构", "sub": tgt["sub"], "item": tgt["item"], "name": tgt["name"],
             "row": tgt["row"] - 1, "join": True},
            {"div": "主体结构", "sub": "", "item": "", "name": "模板里没有的一道工序",
             "row": 5, "join": True}]
    fx, un = core.reconcile_rows(back, ui.template.get())
    if fx != [(tgt["name"], tgt["row"] - 1, tgt["row"])] or back[0]["row"] != tgt["row"]:
        raise AssertionError("旧清单的模板行号没按名称回正：%s" % (fx,))
    if [n for n, _r in un] != ["模板里没有的一道工序"]:
        raise AssertionError("对不上模板的行没报出来：%s" % (un,))
    ui.tree.selection_set("地基与基础")
    bb = ui.tree.bbox("地基与基础", "#3")     # 格子中心：bbox 边界和 identify_column 差几像素
    if ui._seg_click(type("E", (), {"x": bb[0] + bb[2] // 2, "y": bb[1] + 3})()) != "break":
        raise AssertionError("点「段数·部位」那格没弹出部位选择")
    tops = [w for w in ui.root.winfo_children()
            if isinstance(w, tk.Toplevel) and "部位" in _tcl_str(w.title())]
    if not tops:
        raise AssertionError("部位弹窗没开出来：%s" % [w.title() for w in ui.root.winfo_children()])

    def _find(w, text):
        for c in w.winfo_children():
            if isinstance(c, ttk.Button) and _tcl_str(c.cget("text")) == text:
                return c
            hit = _find(c, text)
            if hit is not None:
                return hit
        return None

    _find(tops[-1], "确定").invoke()
    pick = ui.rows["地基与基础"]["seg_pick"]
    if pick[:2] != ["垫层", "基础"]:
        raise AssertionError("部位弹窗确定后没记下勾选：%s" % pick)
    if "垫层" not in str(_tcl_str(ui.tree.item("地基与基础", "values")[2])):
        raise AssertionError("段数那格没显示已选部位：%s" % ui.tree.item("地基与基础", "values"))
    b2 = ui.tree.bbox("地基与基础", "#2")
    if ui._seg_click(type("E", (), {"x": b2[0] + b2[2] // 2, "y": b2[1] + 3})()) is not None:
        raise AssertionError("点起始日期那格不该触发部位弹窗")

    # 部位库：弹窗里直接加部位 → 存进数据目录，所有分部共用；取前 N 个超出时自动续层
    ui.part_path = os.path.join(d, "部位库.txt")     # 别写到用户真实的部位库里
    ui.part_lib = []
    core.set_part_lib([])
    ui._pick_segs("主体结构")
    seg_wins = [w for w in ui.root.winfo_children()
                 if isinstance(w, tk.Toplevel) and "部位" in _tcl_str(w.title())]
    if len(seg_wins) != 1:
        raise AssertionError("主体结构的部位弹窗没单独开出来：%d 个" % len(seg_wins))
    w2 = seg_wins[0]
    ents = _descend(w2, ttk.Entry)
    if len(ents) != 2:
        raise AssertionError("部位弹窗里该有「取前 N 个」和「新部位」两个输入框：%d 个" % len(ents))
    ents[-1].delete(0, "end")
    ents[-1].insert(0, "十三层")
    _find(w2, "加入部位库并勾上").invoke()
    if not os.path.isfile(ui.part_path):
        raise AssertionError("加了部位却没写部位库文件：%s" % ui.part_path)
    if core.load_part_lib(ui.part_path) != ["十三层"]:
        raise AssertionError("部位库文件内容不对：%s" % core.load_part_lib(ui.part_path))
    _find(w2, "确定").invoke()
    if "十三层" not in ui.rows["主体结构"]["seg_pick"]:
        raise AssertionError("加进来的部位没被勾上：%s" % ui.rows["主体结构"]["seg_pick"])
    ui._pick_segs("主体结构")
    w3 = [w for w in ui.root.winfo_children()
          if isinstance(w, tk.Toplevel) and "部位" in _tcl_str(w.title())][-1]
    q = _descend(w3, ttk.Entry)[0]
    q.delete(0, "end")
    q.insert(0, "15")
    _find(w3, "按数字勾").invoke()
    chk = [c for c in _descend(w3, ttk.Checkbutton) if _tcl_str(c.cget("variable"))
           and ui.root.getvar(_tcl_str(c.cget("variable")))]
    if len(chk) != 15:
        raise AssertionError("「取前 15 个」没勾满 15 个部位：%d 个" % len(chk))
    _find(w3, "确定").invoke()
    core.set_part_lib([])
    if ui.rows["主体结构"]["segments"] != "15":
        raise AssertionError("取前 15 个后段数没跟着变：%s" % ui.rows["主体结构"]["segments"])
    if core.load_part_lib(ui.part_path)[-2:] != ["十四层", "十五层"]:
        raise AssertionError("取前 15 个没把层数自动续进部位库：%s" % core.load_part_lib(ui.part_path))
    probe.destroy()
    res = ("自检 OK：日期格 %d，追加节点 %d，错误 %d，峰值当日 %d，"
           "主体起止 %s→%s（没越过你填的结束日期），导管敷设/等电位 %s（与该层模板·钢筋报验同一天），"
           "接地装置·防雷引下线 %s（与基础浇筑同一天、不分层），"
           "模板/钢筋报验＝浇筑前一天、现浇结构默认不排、构造柱=填充墙+1（%s），"
           "基础段数 2 时垫层/基础都填在混凝土施工行、模板钢筋只落基础（垫层不记钢筋模板），"
           "段数 6 地下各层先下后上、主体段数 9 自动补八层/九层、"
           "外墙饰面砖按东南西北四立面，台账只留有日期的行（%s），只勾「基础梁柱」也留得住，"
           "没有能做垫层的行时自动补「混凝土施工」（垫层 %s），"
           "台账打开停在首行（冻结 A3、光标 A3），"
           "部位库可自定义层数（取前 15 个自动续到十五层、台账补「十三层」列），"
           "自己加的部位（渠底、水渠两侧、二十层）就算工序没勾「按段」也照样按部位成列出日期（%s），"
           "界面默认段数 基础/主体 3、其余不分层，筛选框可选检验批、单击段数可选部位、"
           "旧清单行号可按名称回正，台账 %s"
           % (written, appended, len(sch.errors), sch.peak_day, s0, s1,
              "、".join("%s %s" % (s or "不分层", d) for s, d in sorted(conduit.items(), key=str)),
              "接地装置 %s、防雷引下线 %s" % (
                  [v for k, v in sch.dates.items() if k[0] == "建筑电气" and k[1] == 13][0],
                  [v for k, v in sch.dates.items() if k[0] == "建筑电气" and k[1] == 64][0]),
              "、".join("%s %s" % (s or "不分层", d) for s, d in sorted(gzz.items(), key=str)),
              [n for n in sch.notes if "台账只保留" in str(n)][0] if any(
                  "台账只保留" in str(n) for n in sch.notes) else "没写裁剪情况",
              c7["垫层"], c9["渠底"], ledger))
    return res


def main():
    if "自检" in sys.argv[1:] or "--selftest" in sys.argv[1:]:
        selftest()
        return
    root = tk.Tk()
    try:
        root.call("tk", "scaling", 1.25)
    except Exception:
        pass
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
