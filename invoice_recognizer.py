#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
发票识别工具（离线版）v4.0
核心字段（全部完整提取）：
  发票号码 / 发票类型 / 开票日期
  购买方名称 + 识别号
  销售方名称 + 识别号
  明细：项目名称 / 规格型号 / 单位 / 数量 / 单价 / 金额 / 税率 / 税额
  价税合计
完全离线，无需 API Key
"""

import os, sys, re, subprocess, threading
import xml.etree.ElementTree as ET
from pathlib import Path
from datetime import datetime

# ── PyInstaller 支持 ──────────────────────────────────────────────────
def resource_path(rel: str) -> str:
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, rel)

def _setup_tesseract():
    import pytesseract as _pt
    emb = resource_path(os.path.join("tesseract", "tesseract.exe"))
    if os.path.isfile(emb):
        _pt.pytesseract.tesseract_cmd = emb
        os.environ["TESSDATA_PREFIX"] = resource_path("tesseract")
        return
    import shutil
    sys_t = shutil.which("tesseract")
    if sys_t:
        _pt.pytesseract.tesseract_cmd = sys_t
        return
    for p in [
        r"C:\Program Files\Tesseract-OCR	esseract.exe",
        r"C:\Program Files (x86)\Tesseract-OCR	esseract.exe",
    ]:
        if os.path.isfile(p):
            _pt.pytesseract.tesseract_cmd = p
            return

_setup_tesseract()

import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import pdfplumber
import pytesseract
from PIL import Image, ImageFilter, ImageEnhance

# ── 支持格式 ──────────────────────────────────────────────────────────────────
IMAGE_EXTS = {".jpg", ".jpeg", ".png", ".bmp", ".tiff", ".tif", ".webp"}
PDF_EXTS   = {".pdf"}
XML_EXTS   = {".xml", ".ofd"}
ALL_EXTS   = IMAGE_EXTS | PDF_EXTS | XML_EXTS

# ════════════════════════════════════════════════════════════════════════════
#  OCR 环境检测
# ════════════════════════════════════════════════════════════════════════════
def check_tesseract():
    try:
        ver   = pytesseract.get_tesseract_version()
        langs = pytesseract.get_languages()
        chi   = any(l.startswith("chi") for l in langs)
        return True, chi, str(ver)
    except Exception as e:
        return False, False, str(e)

# ════════════════════════════════════════════════════════════════════════════
#  文本提取（PDF文字层 > 扫描OCR > XML解析）
# ════════════════════════════════════════════════════════════════════════════
def preprocess_img(img: Image.Image) -> Image.Image:
    if img.mode != "L":
        img = img.convert("L")
    w, h = img.size
    if max(w, h) < 2000:
        s = 2400 / max(w, h)
        img = img.resize((int(w*s), int(h*s)), Image.LANCZOS)
    img = ImageEnhance.Contrast(img).enhance(1.6)
    img = img.filter(ImageFilter.UnsharpMask(radius=1, percent=150))
    return img

def do_ocr(img: Image.Image, chi: bool) -> str:
    proc = preprocess_img(img)
    lang = "chi_sim+eng" if chi else "eng"
    try:
        return pytesseract.image_to_string(proc, lang=lang, config="--oem 3 --psm 6")
    except Exception:
        try:
            return pytesseract.image_to_string(proc, lang="eng", config="--oem 3 --psm 6")
        except Exception:
            return ""

def get_text(filepath: str, chi: bool) -> str:
    ext = Path(filepath).suffix.lower()

    if ext == ".pdf":
        # 优先提取文字层
        try:
            with pdfplumber.open(filepath) as pdf:
                raw = "\n".join(p.extract_text() or "" for p in pdf.pages).strip()
            if len(raw) > 40:
                return raw
        except Exception:
            pass
        # 扫描件转图片OCR
        parts = []
        try:
            with pdfplumber.open(filepath) as pdf:
                for page in pdf.pages:
                    pil = page.to_image(resolution=220).original.convert("RGB")
                    parts.append(do_ocr(pil, chi))
        except Exception as e:
            return f"[PDF错误:{e}]"
        return "\n".join(parts)

    elif ext in IMAGE_EXTS:
        try:
            return do_ocr(Image.open(filepath).convert("RGB"), chi)
        except Exception as e:
            return f"[图片错误:{e}]"

    elif ext in XML_EXTS:
        try:
            tree = ET.parse(filepath)
            root = tree.getroot()
            lines = []
            for el in root.iter():
                tag = re.sub(r"\{.*?\}", "", el.tag)
                if el.text and el.text.strip():
                    lines.append(f"{tag}:{el.text.strip()}")
            return "\n".join(lines)
        except Exception as e:
            return f"[XML错误:{e}]"

    return ""

# ════════════════════════════════════════════════════════════════════════════
#  正则解析 —— 基于真实电子发票PDF文字结构精确匹配
# ════════════════════════════════════════════════════════════════════════════

def _c(s): return s.replace(",", "").replace("，", "").strip()

def parse_invoice(text: str) -> dict:
    """
    从发票文字中提取所有核心字段。
    支持电子发票/增值税发票/收据等常见格式。
    """
    result = {}

    # ── 1. 发票类型 ───────────────────────────────────────────────────────────
    m = re.search(r'(电子发票（[^）\n]+）|增值税电子[^\n]{0,10}发票|增值税[^\n]{0,6}发票|普通发票|专用发票)', text)
    result["invoice_type"] = m.group(1).strip() if m else ""

    # ── 2. 发票号码（8~20位纯数字，电子发票为20位）────────────────────────────
    m = re.search(r'发票号码[：:码]?\s*(\d{8,20})', text)
    result["invoice_number"] = m.group(1) if m else ""

    # ── 3. 开票日期 ───────────────────────────────────────────────────────────
    m = re.search(r'开票日期[：:]\s*(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日', text)
    if not m:
        m = re.search(r'(\d{4})[年\-/.](\d{1,2})[月\-/.](\d{1,2})', text)
    result["invoice_date"] = (
        f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}" if m else ""
    )

    # ── 4. 购买方 & 销售方名称 ────────────────────────────────────────────────
    # 电子发票文字层特征：同一行出现"名称：XXX 销 名称：YYY"
    # 用"名称："分割，取第1、2个
    name_parts = re.findall(
        r'名称[：:]([\u4e00-\u9fa5A-Za-z（）()&·\-\d]{2,50}?)(?=\s+(?:销|购|统|$)|\s*[\n\r])',
        text
    )
    # 如果上面没取到，用更宽松的方式
    if len(name_parts) < 2:
        name_parts = re.findall(
            r'名称[：:]\s*([\u4e00-\u9fa5A-Za-z（）()&·\-\d]{2,60})',
            text
        )
    result["buyer_name"]  = name_parts[0].strip() if len(name_parts) > 0 else ""
    result["seller_name"] = name_parts[1].strip() if len(name_parts) > 1 else ""

    # ── 5. 购买方 & 销售方识别号 ──────────────────────────────────────────────
    # 匹配"统一社会信用代码/纳税人识别号：XXXXXXXX"
    taxids = re.findall(
        r'(?:统一社会信用代码[/／]纳税人识别号|纳税人识别号)[：:]\s*([A-Z0-9]{15,20})',
        text
    )
    # 兜底：找所有合法税号（15/18/20位，含字母）
    if len(taxids) < 2:
        all_ids = re.findall(r'\b([A-Z][A-Z0-9]{14,19}|[0-9]{6}[A-Z0-9]{9,14})\b', text)
        all_ids = [t for t in all_ids if not re.fullmatch(r'\d{8,12}', t)]
        for t in all_ids:
            if t not in taxids:
                taxids.append(t)
    result["buyer_taxid"]  = taxids[0] if len(taxids) > 0 else ""
    result["seller_taxid"] = taxids[1] if len(taxids) > 1 else ""

    # ── 6. 价税合计 ───────────────────────────────────────────────────────────
    # 优先取"（小写）¥XXX"
    m = re.search(r'[（(]小写[)）]\s*[¥￥]([\d,.]+)', text)
    if not m:
        m = re.search(r'价税合计[\s\S]{0,40}?[¥￥]([\d,.]+)', text)
    if not m:
        # 取所有¥金额中最大值
        amts = [float(_c(x)) for x in re.findall(r'[¥￥]([\d,.]+)', text) if _c(x)]
        result["total"] = f"{max(amts):.2f}" if amts else ""
    else:
        result["total"] = _c(m.group(1))

    # ── 7. 明细行提取 ─────────────────────────────────────────────────────────
    result["details"] = parse_details(text)

    return result


def parse_details(text: str) -> list:
    """
    提取发票明细行（支持多行明细）。
    返回列表，每项：{name, spec, unit, qty, price, amount, tax_rate, tax_amount}
    """
    items = []

    # ── 找到明细表格区域（项目名称表头 到 合计行之间）────────────────────────
    block_m = re.search(
        r'项目名称[\s\S]{0,200}?(?:规格型号|单\s*位|数\s*量)([\s\S]{0,3000}?)(?=\n合\s+计|\n价税合计)',
        text
    )
    block = block_m.group(1) if block_m else text

    # ── 逐行扫描 ──────────────────────────────────────────────────────────────
    lines = block.split("\n")
    for line in lines:
        line = line.strip()
        if not line:
            continue
        # 跳过表头行
        if re.search(r'^(项目名称|规格型号|单\s*位|数\s*量|单\s*价|金\s*额|税率|税\s*额)', line):
            continue
        # 跳过合计/价税行
        if re.search(r'^(合\s*计|价税合计|小计)', line):
            continue

        # 模式A：名称 [规格] [单位] 数量 单价 金额 [税率] [税额]
        # 电子发票典型格式：*电信服务*电信服务  1  288  288.00  *  *
        m = re.match(
            r'^(\*?[\u4e00-\u9fa5A-Za-z*\-/\d（）()@#_\s]{1,40}?)\s+'  # 项目名称
            r'([\d.]+)\s+'            # 数量
            r'([\d,.]+)\s+'           # 单价
            r'([\d,.]+)'              # 金额
            r'(?:\s+([\d%.]+|\*))?' + # 税率（可选）
            r'(?:\s+([\d,.]+|\*))?',   # 税额（可选）
            line
        )
        if m:
            name = m.group(1).strip()
            if len(name) < 1:
                continue
            # 去掉项目名称中可能夹带的规格/单位（空格前缀的短词）
            # 如 "*电信服务*电信服务  批  1  288  288.00"
            # 再试一次带单位的格式
            m2 = re.match(
                r'^(\*?[\u4e00-\u9fa5A-Za-z*\-/\d（）()@#_\s]{1,40}?)\s+'
                r'([\u4e00-\u9fa5A-Za-z\-/]{0,8})\s+'   # 规格型号
                r'([件个台套批箱千克公斤吨米升ℓkgKGm²㎡元次]{0,4})\s*'  # 单位
                r'([\d.]+)\s+'
                r'([\d,.]+)\s+'
                r'([\d,.]+)'
                r'(?:\s+([\d%.]+|\*))?'
                r'(?:\s+([\d,.]+|\*))?',
                line
            )
            if m2 and m2.group(4):
                items.append({
                    "name":       m2.group(1).strip(),
                    "spec":       m2.group(2).strip(),
                    "unit":       m2.group(3).strip(),
                    "qty":        _c(m2.group(4)),
                    "price":      _c(m2.group(5)),
                    "amount":     _c(m2.group(6)),
                    "tax_rate":   m2.group(7).strip() if m2.group(7) else "",
                    "tax_amount": _c(m2.group(8)) if m2.group(8) and m2.group(8)!="*" else "",
                })
            else:
                items.append({
                    "name":       name,
                    "spec":       "",
                    "unit":       "",
                    "qty":        _c(m.group(2)),
                    "price":      _c(m.group(3)),
                    "amount":     _c(m.group(4)),
                    "tax_rate":   m.group(5).strip() if m.group(5) else "",
                    "tax_amount": _c(m.group(6)) if m.group(6) and m.group(6)!="*" else "",
                })

    # ── 兜底：若上面没解析到，用宽松模式扫整文 ──────────────────────────────
    if not items:
        for m in re.finditer(
            r'^([^\d\n\r，,；;]{2,35}?)\s+([\d.]+)\s+([\d,.]+)\s+([\d,.]+)',
            text, re.MULTILINE
        ):
            skip = {"名称","规格","单位","数量","单价","金额","合计","税率","税额","项目"}
            name = m.group(1).strip()
            if name in skip or len(name) < 2:
                continue
            items.append({
                "name": name, "spec": "", "unit": "",
                "qty": _c(m.group(2)), "price": _c(m.group(3)),
                "amount": _c(m.group(4)), "tax_rate": "", "tax_amount": "",
            })

    return items


# ════════════════════════════════════════════════════════════════════════════
#  Excel 输出
#  布局：主字段（跨行合并）+ 右侧每行一条明细
# ════════════════════════════════════════════════════════════════════════════

MAIN_H = [
    "文件名", "发票类型", "发票号码", "开票日期",
    "购买方名称", "购买方识别号",
    "销售方名称", "销售方识别号",
    "价税合计", "识别状态"
]
DETAIL_H = ["项目名称", "规格型号", "单位", "数量", "单价", "金额", "税率", "税额"]
ALL_H = MAIN_H + DETAIL_H

THIN  = Side(style="thin", color="BFBFBF")
BDR   = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
CTR   = Alignment(horizontal="center", vertical="center", wrap_text=True)
LFT   = Alignment(horizontal="left",   vertical="center", wrap_text=True)

T_FILL = PatternFill("solid", fgColor="1F4E79")   # 表头
T_FONT = Font(name="Arial", bold=True, color="FFFFFF", size=10)
M_FILL = PatternFill("solid", fgColor="DEEAF1")   # 主字段行
D_FILL = PatternFill("solid", fgColor="FFFFFF")   # 明细奇行
D_ALT  = PatternFill("solid", fgColor="F5F5F5")   # 明细偶行
OK_F   = PatternFill("solid", fgColor="C6EFCE")
WN_F   = PatternFill("solid", fgColor="FFEB9C")
ER_F   = PatternFill("solid", fgColor="FFCCCC")

WIDTHS = {
    "文件名":22, "发票类型":18, "发票号码":22, "开票日期":12,
    "购买方名称":28, "购买方识别号":22,
    "销售方名称":28, "销售方识别号":22,
    "价税合计":12, "识别状态":14,
    "项目名称":28, "规格型号":14, "单位":7,
    "数量":10, "单价":12, "金额":12, "税率":8, "税额":10,
}
# 数字类列居中（1-based index in ALL_H）
CTR_IDX = {4, 9, 13, 14, 15, 16, 17, 18}

def _cell(ws, r, c, v, fill, font, align):
    cell = ws.cell(r, c, v)
    cell.fill = fill; cell.font = font
    cell.alignment = align; cell.border = BDR

def save_excel(records: list, out_path: str):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "发票汇总"

    # 列宽
    for ci, h in enumerate(ALL_H, 1):
        ws.column_dimensions[get_column_letter(ci)].width = WIDTHS.get(h, 14)
    ws.row_dimensions[1].height = 26

    # 表头行
    for ci, h in enumerate(ALL_H, 1):
        _cell(ws, 1, ci, h, T_FILL, T_FONT, CTR)
    ws.freeze_panes = "A2"

    norm = Font(name="Arial", size=9)
    cur  = 2

    for rec in records:
        d       = rec["data"]
        fname   = rec["filename"]
        status  = rec["status"]
        details = d.get("details") or [{}]

        ok = status == "成功"
        pt = "部分" in status
        st_fill = OK_F if ok else (WN_F if pt else ER_F)
        st_col  = "375623" if ok else ("7D6608" if pt else "9C0006")
        st_font = Font(name="Arial", size=9, bold=True, color=st_col)

        n_rows = len(details)

        for di, det in enumerate(details):
            ri = cur + di
            ws.row_dimensions[ri].height = 18

            # 主字段（第一明细行写入）
            if di == 0:
                main_vals = [
                    fname,
                    d.get("invoice_type", ""),
                    d.get("invoice_number", ""),
                    d.get("invoice_date", ""),
                    d.get("buyer_name", ""),
                    d.get("buyer_taxid", ""),
                    d.get("seller_name", ""),
                    d.get("seller_taxid", ""),
                    d.get("total", ""),
                    status,
                ]
                for ci, val in enumerate(main_vals, 1):
                    al = CTR if ci in CTR_IDX else LFT
                    fl = st_fill if ci == 10 else M_FILL
                    fn = st_font if ci == 10 else norm
                    _cell(ws, ri, ci, val, fl, fn, al)
            else:
                # 后续行主字段留空（合并后不显示）
                for ci in range(1, len(MAIN_H) + 1):
                    _cell(ws, ri, ci, "", M_FILL, norm,
                          CTR if ci in CTR_IDX else LFT)

            # 明细字段
            df = D_FILL if di % 2 == 0 else D_ALT
            det_vals = [
                det.get("name", ""),
                det.get("spec", ""),
                det.get("unit", ""),
                det.get("qty", ""),
                det.get("price", ""),
                det.get("amount", ""),
                det.get("tax_rate", ""),
                det.get("tax_amount", ""),
            ]
            for ci, val in enumerate(det_vals, len(MAIN_H) + 1):
                al = CTR if ci in CTR_IDX else LFT
                _cell(ws, ri, ci, val, df, norm, al)

        # 合并主字段（跨多明细行）
        if n_rows > 1:
            for ci in range(1, len(MAIN_H) + 1):
                ws.merge_cells(
                    start_row=cur, start_column=ci,
                    end_row=cur + n_rows - 1, end_column=ci
                )
                ws.cell(cur, ci).alignment = CTR if ci in CTR_IDX else LFT

        cur += n_rows

    # 汇总统计行
    ws.append([])
    ok_n  = sum(1 for r in records if r["status"] == "成功")
    pt_n  = sum(1 for r in records if "部分" in r["status"])
    er_n  = len(records) - ok_n - pt_n
    ws.append([
        f"共 {len(records)} 张",
        f"✅ 成功 {ok_n}",
        f"⚠ 部分识别 {pt_n}",
        f"❌ 失败 {er_n}",
        "", "", "", "", "",
        f"生成时间：{datetime.now().strftime('%Y-%m-%d %H:%M')}",
    ])
    for ci in range(1, 11):
        c = ws.cell(ws.max_row, ci)
        c.font = Font(name="Arial", bold=True, size=9, color="1F4E79")

    wb.save(out_path)


# ════════════════════════════════════════════════════════════════════════════
#  GUI
# ════════════════════════════════════════════════════════════════════════════
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("发票识别工具（离线版）v4.0")
        self.geometry("800x660")
        self.resizable(True, True)
        self.configure(bg="#F0F4F8")
        self._running = False
        self._tess_ok, self._chi_ok, self._tess_ver = check_tesseract()
        self._build_ui()
        self._env_hint()

    def _build_ui(self):
        # ── 顶栏 ──────────────────────────────────────────────────────────────
        top = tk.Frame(self, bg="#1F4E79", height=50)
        top.pack(fill="x"); top.pack_propagate(False)
        tk.Label(top, text="🧾  发票识别工具  （离线版 v4.0）",
                 bg="#1F4E79", fg="white",
                 font=("Arial", 13, "bold")).pack(side="left", padx=16, pady=12)
        self.lbl_env = tk.Label(top, text="", bg="#1F4E79", font=("Arial", 9))
        self.lbl_env.pack(side="right", padx=14)

        # ── 目录选择 ──────────────────────────────────────────────────────────
        f1 = tk.LabelFrame(self, text=" 📁 发票目录 ",
                           bg="#F0F4F8", font=("Arial", 9, "bold"), fg="#1F4E79")
        f1.pack(fill="x", padx=16, pady=(12, 4))
        self.var_dir = tk.StringVar()
        tk.Entry(f1, textvariable=self.var_dir, font=("Arial", 10),
                 width=62).pack(side="left", padx=8, pady=8)
        tk.Button(f1, text="选择目录", font=("Arial", 9),
                  bg="#2E75B6", fg="white", relief="flat", padx=10,
                  command=self._choose_dir).pack(side="left", padx=4)

        # ── 选项 ──────────────────────────────────────────────────────────────
        f2 = tk.Frame(self, bg="#F0F4F8")
        f2.pack(fill="x", padx=18, pady=2)
        self.var_recurse = tk.BooleanVar(value=False)
        tk.Checkbutton(f2, text="包含子目录", variable=self.var_recurse,
                       bg="#F0F4F8", font=("Arial", 9)).pack(side="left")
        self.var_raw = tk.BooleanVar(value=False)
        tk.Checkbutton(f2, text="显示 OCR 原文（调试）", variable=self.var_raw,
                       bg="#F0F4F8", font=("Arial", 9)).pack(side="left", padx=14)
        tk.Label(f2, text="PDF / JPG / PNG / BMP / TIFF / XML / OFD",
                 bg="#F0F4F8", font=("Arial", 9), fg="#888").pack(side="right")

        # ── 日志框 ────────────────────────────────────────────────────────────
        f3 = tk.LabelFrame(self, text=" 识别日志 ",
                           bg="#F0F4F8", font=("Arial", 9, "bold"), fg="#1F4E79")
        f3.pack(fill="both", expand=True, padx=16, pady=6)
        self.txt = tk.Text(f3, font=("Consolas", 9), bg="#1E1E2E",
                           fg="#CDD6F4", state="disabled", wrap="word")
        sb = tk.Scrollbar(f3, command=self.txt.yview)
        self.txt.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.txt.pack(fill="both", expand=True, padx=4, pady=4)
        self.txt.tag_config("ok",   foreground="#A6E3A1")
        self.txt.tag_config("err",  foreground="#F38BA8")
        self.txt.tag_config("warn", foreground="#FAB387")
        self.txt.tag_config("info", foreground="#89DCEB")
        self.txt.tag_config("raw",  foreground="#6C7086")
        self.txt.tag_config("det",  foreground="#CBA6F7")
        self.txt.tag_config("field",foreground="#F9E2AF")

        # ── 进度条 ────────────────────────────────────────────────────────────
        self.pb = ttk.Progressbar(self, mode="determinate")
        self.pb.pack(fill="x", padx=16, pady=2)

        # ── 按钮栏 ────────────────────────────────────────────────────────────
        f4 = tk.Frame(self, bg="#F0F4F8")
        f4.pack(fill="x", padx=16, pady=(4, 14))
        self.btn = tk.Button(f4, text="▶  开始识别",
                             font=("Arial", 11, "bold"),
                             bg="#1F4E79", fg="white", relief="flat",
                             padx=20, pady=6, command=self._start)
        self.btn.pack(side="left")
        tk.Button(f4, text="清空日志", font=("Arial", 9),
                  bg="#555", fg="white", relief="flat", padx=10,
                  command=self._clear).pack(side="left", padx=10)
        tk.Button(f4, text="安装说明", font=("Arial", 9),
                  bg="#70AD47", fg="white", relief="flat", padx=10,
                  command=self._help).pack(side="left", padx=4)
        self.lbl_st = tk.Label(f4, text="就绪", bg="#F0F4F8",
                               font=("Arial", 9), fg="#555")
        self.lbl_st.pack(side="right")

    def _env_hint(self):
        if not self._tess_ok:
            self.lbl_env.config(
                text="⚠ 未检测到 Tesseract（仅 PDF 文字版可用）", fg="#F38BA8")
        elif self._chi_ok:
            self.lbl_env.config(
                text=f"✅ Tesseract {self._tess_ver}  中文包就绪", fg="#A6E3A1")
        else:
            self.lbl_env.config(
                text=f"⚠ Tesseract {self._tess_ver}  缺少中文包", fg="#FAB387")

    def _choose_dir(self):
        d = filedialog.askdirectory(title="选择发票所在目录")
        if d: self.var_dir.set(d)

    def _clear(self):
        self.txt.config(state="normal")
        self.txt.delete("1.0", "end")
        self.txt.config(state="disabled")

    def _log(self, msg, tag="info"):
        self.txt.config(state="normal")
        self.txt.insert("end", msg + "\n", tag)
        self.txt.see("end")
        self.txt.config(state="disabled")
        self.update_idletasks()

    def _help(self):
        messagebox.showinfo("Tesseract 安装说明",
            "【仅识别图片/扫描件时需要安装】\n\n"
            "Windows：\n"
            "  https://github.com/UB-Mannheim/tesseract/wiki\n"
            "  安装时勾选 Chinese Simplified\n\n"
            "macOS：\n"
            "  brew install tesseract tesseract-lang\n\n"
            "Ubuntu/Debian：\n"
            "  sudo apt install tesseract-ocr tesseract-ocr-chi-sim\n\n"
            "提示：电子发票 PDF 文字版无需 Tesseract。"
        )

    def _start(self):
        if self._running: return
        src = self.var_dir.get().strip()
        if not src or not os.path.isdir(src):
            messagebox.showwarning("提示", "请选择有效的发票目录"); return
        default = f"发票汇总_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        out = filedialog.asksaveasfilename(
            title="保存 Excel 到…", initialfile=default,
            defaultextension=".xlsx",
            filetypes=[("Excel 文件", "*.xlsx"), ("所有文件", "*.*")]
        )
        if not out: return
        self._running = True
        self.btn.config(state="disabled", text="识别中…")
        threading.Thread(
            target=self._run,
            args=(src, out, self.var_recurse.get(), self.var_raw.get()),
            daemon=True
        ).start()

    def _run(self, src, out, recurse, showraw):
        try:
            if recurse:
                files = sorted(str(p) for p in Path(src).rglob("*")
                               if p.suffix.lower() in ALL_EXTS)
            else:
                files = sorted(str(p) for p in Path(src).iterdir()
                               if p.is_file() and p.suffix.lower() in ALL_EXTS)

            if not files:
                self.after(0, lambda: messagebox.showinfo(
                    "提示", "未找到支持的发票文件\n支持：PDF/JPG/PNG/BMP/TIFF/XML/OFD"))
                return

            self._log(f"📂  目录：{src}", "info")
            self._log(f"📄  共找到 {len(files)} 个文件\n", "info")
            self.after(0, lambda: self.pb.config(maximum=len(files), value=0))

            records = []
            for idx, fp in enumerate(files, 1):
                fname = os.path.basename(fp)
                self._log(f"[{idx}/{len(files)}]  {fname}", "info")
                try:
                    text = get_text(fp, self._chi_ok)
                    if showraw:
                        self._log("  原文: " + text[:300].replace("\n", "↵")[:200] + "…", "raw")
                    if not text or (text.startswith("[") and text.endswith("]")):
                        raise ValueError(text or "文字提取为空")

                    data = parse_invoice(text)

                    # 判断质量（5个核心字段）
                    key = [data["invoice_number"], data["buyer_name"],
                           data["buyer_taxid"], data["seller_name"], data["seller_taxid"]]
                    filled = sum(1 for f in key if f)
                    status = "成功" if filled >= 4 else (
                        "部分识别" if filled >= 2 else "识别不足")

                    # 日志显示关键字段
                    self._log(f"  ✦ 类型：{data['invoice_type']}  "
                              f"号码：{data['invoice_number']}  "
                              f"日期：{data['invoice_date']}", "field")
                    self._log(f"  ✦ 购买方：{data['buyer_name']}", "field")
                    self._log(f"    识别号：{data['buyer_taxid']}", "field")
                    self._log(f"  ✦ 销售方：{data['seller_name']}", "field")
                    self._log(f"    识别号：{data['seller_taxid']}", "field")
                    if data["details"]:
                        for i, det in enumerate(data["details"], 1):
                            self._log(
                                f"  ✦ 明细{i}：{det.get('name','')}  "
                                f"数量:{det.get('qty','')}  "
                                f"单价:{det.get('price','')}  "
                                f"金额:{det.get('amount','')}  "
                                f"税率:{det.get('tax_rate','')}", "det")
                    self._log(f"  ✦ 价税合计：¥{data['total']}  [{status}]",
                              "ok" if status == "成功" else "warn")
                    self._log("", "info")

                except Exception as e:
                    data = {
                        "invoice_type": "", "invoice_number": "", "invoice_date": "",
                        "buyer_name": "", "buyer_taxid": "",
                        "seller_name": "", "seller_taxid": "",
                        "total": "", "details": []
                    }
                    status = f"失败：{str(e)[:50]}"
                    self._log(f"  ❌ {e}\n", "err")

                records.append({"filename": fname, "data": data, "status": status})
                v = idx
                self.after(0, lambda x=v: self.pb.config(value=x))
                self.after(0, lambda i=idx, t=len(files):
                           self.lbl_st.config(text=f"{i}/{t}"))

            self._log("📊  正在写入 Excel…", "info")
            save_excel(records, out)

            ok_n  = sum(1 for r in records if r["status"] == "成功")
            pt_n  = sum(1 for r in records if "部分" in r["status"])
            er_n  = len(records) - ok_n - pt_n
            self._log(f"\n🎉  完成！成功 {ok_n} / 部分 {pt_n} / 失败 {er_n}", "ok")
            self._log(f"💾  文件：{out}", "ok")
            self.after(0, lambda: messagebox.showinfo(
                "完成",
                f"识别完成！\n\n"
                f"✅ 成功：{ok_n} 张\n"
                f"⚠  部分识别：{pt_n} 张\n"
                f"❌ 失败：{er_n} 张\n\n"
                f"文件已保存：{out}"
            ))

        except Exception as e:
            self._log(f"\n❌ 程序错误：{e}", "err")
            self.after(0, lambda: messagebox.showerror("错误", str(e)))
        finally:
            self._running = False
            self.after(0, lambda: self.btn.config(state="normal", text="▶  开始识别"))
            self.after(0, lambda: self.lbl_st.config(text="就绪"))


if __name__ == "__main__":
    app = App()
    app.mainloop()
