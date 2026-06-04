#!/usr/bin/env python3
"""
Barcode Word Generator
Reads SAP ID Excel → generates Code128 barcodes → inserts into Word document
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import threading
import os
import textwrap
from io import BytesIO

import pandas as pd
import barcode
from barcode.writer import ImageWriter
from docx import Document
from docx.shared import Inches, Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


# ── Layout constants ──────────────────────────────────────────────
COLS_PER_ROW   = 3          # barcodes per table row
WRAP_WIDTH     = 28         # characters before wrapping title
BARCODE_W_IN   = 2.2        # barcode image width (inches)
BARCODE_H_OPT  = 12         # barcode height option for python-barcode
FONT_TITLE     = "Arial"
FONT_SIZE_TITLE = 10        # pt


def generate_barcode_image(code: str) -> BytesIO:
    """Return PNG bytes for a Code128 barcode (no embedded text)."""
    bc = barcode.get("code128", str(code), writer=ImageWriter())
    buf = BytesIO()
    bc.write(buf, options={
        "write_text":   False,
        "module_height": BARCODE_H_OPT,
        "quiet_zone":   2,
        "dpi":          300,
    })
    buf.seek(0)
    return buf


def wrap_title(col_a: str, col_c: str, width: int = WRAP_WIDTH) -> str:
    """Build 'A. C' title with automatic line-wrapping."""
    full = f"{col_a}. {col_c}".strip()
    return "\n".join(textwrap.wrap(full, width=width))


def set_cell_border(cell):
    """Remove all borders from a table cell."""
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement("w:tcBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), "none")
        el.set(qn("w:sz"), "0")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "auto")
        tcBorders.append(el)
    tcPr.append(tcBorders)


def build_word(df: pd.DataFrame, output_path: str,
               progress_cb=None, status_cb=None):
    """
    Build the Word document.
    Columns used: A(0)=label-part-1, B(1)=barcode-value, C(2)=label-part-2
    Row 0 is the header; data starts at row 1.
    """
    doc  = Document()
    sec  = doc.sections[0]
    sec.page_width   = Cm(21)    # A4
    sec.page_height  = Cm(29.7)
    sec.top_margin   = Cm(1.5)
    sec.bottom_margin = Cm(1.5)
    sec.left_margin  = Cm(1.5)
    sec.right_margin  = Cm(1.5)

    # ── Style defaults ────────────────────────────────────────────
    style = doc.styles["Normal"]
    style.font.name = FONT_TITLE
    style.font.size = Pt(FONT_SIZE_TITLE)

    data_rows = df.iloc[1:].reset_index(drop=True)   # skip header row
    total     = len(data_rows)

    # Build rows of COLS_PER_ROW items
    groups = [data_rows.iloc[i:i+COLS_PER_ROW]
              for i in range(0, total, COLS_PER_ROW)]

    for g_idx, group in enumerate(groups):
        table = doc.add_table(rows=3, cols=COLS_PER_ROW)
        table.style = "Normal Table"

        # Remove table-level borders
        tbl = table._tbl
        tblPr = tbl.find(qn("w:tblPr"))
        if tblPr is None:
            tblPr = OxmlElement("w:tblPr")
            tbl.insert(0, tblPr)
        tblBorders = OxmlElement("w:tblBorders")
        for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
            el = OxmlElement(f"w:{side}")
            el.set(qn("w:val"), "none")
            tblBorders.append(el)
        tblPr.append(tblBorders)

        # Set column widths — calculated from actual cols used this run
        page_content_cm = 21 - 3          # A4 width minus margins
        col_width_cm    = page_content_cm / COLS_PER_ROW
        col_width       = Cm(col_width_cm)
        for col in table.columns:
            for cell in col.cells:
                cell.width = col_width

        # Barcode image must fit inside the cell with a small side margin
        cell_margin_in = 0.15                                          # padding each side
        max_barcode_w  = col_width_cm / 2.54 - cell_margin_in * 2    # cm → inches
        barcode_w      = min(BARCODE_W_IN, max_barcode_w)

        title_row   = table.rows[0]   # row 0: A+C title (top)
        barcode_row = table.rows[1]   # row 1: barcode image (middle)
        code_row    = table.rows[2]   # row 2: B column text (bottom)

        for slot, (_, row) in enumerate(group.iterrows()):
            col_a = str(row.iloc[0]).strip() if pd.notna(row.iloc[0]) else ""
            col_b = str(row.iloc[1]).strip() if pd.notna(row.iloc[1]) else ""
            col_c = str(row.iloc[2]).strip() if pd.notna(row.iloc[2]) else ""

            # ── Row 0: Title (A + C) ──────────────────────────────
            t_cell = title_row.cells[slot]
            set_cell_border(t_cell)
            t_para = t_cell.paragraphs[0]
            t_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            t_para.paragraph_format.space_before = Pt(4)
            t_para.paragraph_format.space_after  = Pt(2)

            title_text = wrap_title(col_a, col_c, WRAP_WIDTH)
            for line_idx, line in enumerate(title_text.split("\n")):
                run = t_para.add_run(("\n" if line_idx else "") + line)
                run.font.name = FONT_TITLE
                run.font.size = Pt(FONT_SIZE_TITLE)

            # ── Row 1: Barcode image ──────────────────────────────
            bc_cell = barcode_row.cells[slot]
            set_cell_border(bc_cell)
            bc_para = bc_cell.paragraphs[0]
            bc_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            bc_para.paragraph_format.space_before = Pt(2)
            bc_para.paragraph_format.space_after  = Pt(2)

            if col_b:
                try:
                    img_buf = generate_barcode_image(col_b)
                    run = bc_para.add_run()
                    run.add_picture(img_buf, width=Inches(barcode_w))
                except Exception as e:
                    bc_para.add_run(f"[ERR: {col_b}]")
            else:
                bc_para.add_run("")

            # ── Row 2: Barcode text (B column) ────────────────────
            c_cell = code_row.cells[slot]
            set_cell_border(c_cell)
            c_para = c_cell.paragraphs[0]
            c_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            c_para.paragraph_format.space_before = Pt(2)
            c_para.paragraph_format.space_after  = Pt(4)
            run = c_para.add_run(col_b)
            run.font.name = FONT_TITLE
            run.font.size = Pt(11)
            run.bold = True

            # Fill empty slots
            for empty_slot in range(len(group), COLS_PER_ROW):
                set_cell_border(title_row.cells[empty_slot])
                set_cell_border(barcode_row.cells[empty_slot])
                set_cell_border(code_row.cells[empty_slot])

            idx = g_idx * COLS_PER_ROW + slot + 1
            if progress_cb:
                progress_cb(int(idx / total * 100))
            if status_cb:
                status_cb(f"处理中 {idx}/{total}：{col_b}")

        doc.add_paragraph()   # small gap between tables

    doc.save(output_path)

    # Notify Windows Explorer to refresh the specific file location
    try:
        import ctypes
        import os
        abs_path = os.path.abspath(output_path)
        ctypes.windll.shell32.SHChangeNotify(
            0x00000008,   # SHCNE_CREATE - a new file was created
            0x0005,       # SHCNF_PATHW  - path is a unicode string
            abs_path,
            None
        )
        ctypes.windll.shell32.SHChangeNotify(
            0x00002000,   # SHCNE_ASSOCCHANGED - general refresh
            0x0000,
            None,
            None
        )
    except Exception:
        pass

    if status_cb:
        status_cb(f"✅ 完成！已保存到：{output_path}")


# ════════════════════════════════════════════════════════════════
#  GUI
# ════════════════════════════════════════════════════════════════

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Barcode Word Generator")
        self.resizable(False, False)
        self._build_ui()

    # ── UI construction ─────────────────────────────────────────
    def _build_ui(self):
        pad = dict(padx=12, pady=6)

        # ── Title ─────────────────────────────────────────────
        hdr = tk.Label(self, text="Barcode Word Generator",
                       font=("Arial", 16, "bold"), fg="#1a5276")
        hdr.grid(row=0, column=0, columnspan=3, pady=(18, 4))

        sub = tk.Label(self,
                       text="从 Excel 读取 SAP ID，生成含条形码的 Word 文档",
                       font=("Arial", 9), fg="#555")
        sub.grid(row=1, column=0, columnspan=3, pady=(0, 16))

        # ── Excel input ────────────────────────────────────────
        tk.Label(self, text="Excel 文件：", anchor="e",
                 width=14).grid(row=2, column=0, **pad, sticky="e")

        self.excel_var = tk.StringVar()
        tk.Entry(self, textvariable=self.excel_var, width=48,
                 state="readonly").grid(row=2, column=1, **pad)
        tk.Button(self, text="浏览…", width=8,
                  command=self._pick_excel).grid(row=2, column=2, padx=(0,12))

        # ── Word output ────────────────────────────────────────
        tk.Label(self, text="输出 Word 文件：", anchor="e",
                 width=14).grid(row=3, column=0, **pad, sticky="e")

        self.word_var = tk.StringVar()
        tk.Entry(self, textvariable=self.word_var, width=48,
                 state="readonly").grid(row=3, column=1, **pad)
        tk.Button(self, text="浏览…", width=8,
                  command=self._pick_word).grid(row=3, column=2, padx=(0,12))

        # ── Layout options ─────────────────────────────────────
        opts_frame = tk.LabelFrame(self, text="布局选项",
                                   font=("Arial", 9, "bold"), padx=10, pady=8)
        opts_frame.grid(row=4, column=0, columnspan=3,
                        padx=12, pady=6, sticky="ew")

        tk.Label(opts_frame, text="每行条码数：").grid(row=0, column=0, sticky="e")
        self.cols_var = tk.IntVar(value=COLS_PER_ROW)
        ttk.Spinbox(opts_frame, from_=1, to=5,
                    textvariable=self.cols_var, width=5).grid(row=0, column=1, padx=6)

        tk.Label(opts_frame, text="标题换行宽度（字符）：").grid(row=0, column=2, sticky="e", padx=(20,0))
        self.wrap_var = tk.IntVar(value=WRAP_WIDTH)
        ttk.Spinbox(opts_frame, from_=10, to=80,
                    textvariable=self.wrap_var, width=5).grid(row=0, column=3, padx=6)

        # ── Progress ───────────────────────────────────────────
        self.progress = ttk.Progressbar(self, length=500, mode="determinate")
        self.progress.grid(row=5, column=0, columnspan=3, padx=12, pady=(10,2))

        self.status_var = tk.StringVar(value="请选择 Excel 文件和输出路径。")
        tk.Label(self, textvariable=self.status_var, fg="#333",
                 font=("Arial", 8), wraplength=500,
                 justify="left").grid(row=6, column=0, columnspan=3, padx=12, pady=(2,6))

        # ── Action buttons ─────────────────────────────────────
        btn_frame = tk.Frame(self)
        btn_frame.grid(row=7, column=0, columnspan=3, pady=(4, 18))

        self.run_btn = tk.Button(btn_frame, text="▶  生成 Word 文档",
                                  font=("Arial", 11, "bold"),
                                  bg="#1a5276", fg="white",
                                  activebackground="#154360",
                                  padx=20, pady=6,
                                  command=self._run)
        self.run_btn.pack(side="left", padx=8)

        tk.Button(btn_frame, text="退出",
                  font=("Arial", 10),
                  padx=16, pady=6,
                  command=self.destroy).pack(side="left", padx=8)

    # ── File pickers ─────────────────────────────────────────────
    def _pick_excel(self):
        path = filedialog.askopenfilename(
            title="选择 Excel 文件",
            filetypes=[("Excel 文件", "*.xlsx *.xls"), ("所有文件", "*.*")])
        if path:
            self.excel_var.set(path)
            # Auto-suggest output path
            if not self.word_var.get():
                base = os.path.splitext(path)[0]
                self.word_var.set(base + "_barcodes.docx")

    def _pick_word(self):
        path = filedialog.asksaveasfilename(
            title="保存 Word 文件",
            defaultextension=".docx",
            filetypes=[("Word 文档", "*.docx"), ("所有文件", "*.*")])
        if path:
            self.word_var.set(path)

    # ── Run in background thread ──────────────────────────────────
    def _run(self):
        excel = self.excel_var.get().strip()
        word  = self.word_var.get().strip()

        if not excel:
            messagebox.showwarning("缺少输入", "请选择 Excel 文件。")
            return
        if not word:
            messagebox.showwarning("缺少输出", "请选择 Word 输出路径。")
            return
        if not os.path.isfile(excel):
            messagebox.showerror("文件不存在", f"找不到文件：\n{excel}")
            return

        global COLS_PER_ROW, WRAP_WIDTH
        COLS_PER_ROW = self.cols_var.get()
        WRAP_WIDTH   = self.wrap_var.get()

        self.run_btn.config(state="disabled")
        self.progress["value"] = 0
        self.status_var.set("正在读取 Excel…")

        def worker():
            try:
                df = pd.read_excel(excel, header=None, dtype=str)
                self._set_status("正在生成条形码…")
                build_word(df, word,
                           progress_cb=self._set_progress,
                           status_cb=self._set_status)
                self.after(0, lambda: messagebox.showinfo(
                    "完成", f"Word 文档已生成：\n{word}"))
            except Exception as e:
                self.after(0, lambda: messagebox.showerror(
                    "错误", f"生成失败：\n{e}"))
                self._set_status(f"❌ 错误：{e}")
            finally:
                self.after(0, lambda: self.run_btn.config(state="normal"))

        threading.Thread(target=worker, daemon=True).start()

    def _set_progress(self, val):
        self.after(0, lambda: self.progress.configure(value=val))

    def _set_status(self, msg):
        self.after(0, lambda: self.status_var.set(msg))


if __name__ == "__main__":
    app = App()
    app.mainloop()