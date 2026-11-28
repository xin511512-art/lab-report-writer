# -*- coding: utf-8 -*-
"""理工科实验报告 Word 生成骨架。

用法：
    from docx_builder import Report
    r = Report(title="射极跟随器——数据处理与分析")
    r.H("一、理论值计算")
    r.P("由基极回路方程解出：")
    r.F("I_{b} = (VCC − U_{BE})/(R_{b}+(1+β)R_{e}) = 11.3/492k = 0.023 mA")
    r.fig("fig1.png", 7.0, "图 1  跟随特性曲线")
    r.save("out.docx")

富文本标记：_{下标}  ^{上标}  **加粗**  `等宽`
直接运行本脚本会生成 _selfcheck.docx 用于验证环境。
"""
import os
import re
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

TOKEN = re.compile(r'(_\{[^}]*\}|\^\{[^}]*\}|\*\*[^*]+\*\*|`[^`]+`)')


class Report:
    """A4 中文实验报告；默认版式经过两页/半页压缩迭代验证。"""

    def __init__(self, title="", subtitle="", *, font_size=12, line_spacing=1.2,
                 margin_tb=2.0, margin_lr=2.2):
        self.doc = Document()
        sec = self.doc.sections[0]
        sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
        sec.top_margin = sec.bottom_margin = Cm(margin_tb)
        sec.left_margin = sec.right_margin = Cm(margin_lr)

        st = self.doc.styles["Normal"]
        st.font.name = "Times New Roman"
        st.font.size = Pt(font_size)
        st.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "宋体")
        st.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
        st.paragraph_format.line_spacing = line_spacing
        st.paragraph_format.space_after = Pt(0)

        self.size = font_size
        if title:
            p = self.doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_after = Pt(6)
            self.rich(p, title, size=15, bold=True, cn="黑体")
        if subtitle:
            p = self.doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_after = Pt(8)
            self.rich(p, subtitle, size=14, bold=True, cn="黑体")

    def rich(self, par, text, size=None, bold=False, cn="宋体", italic=False):
        """解析 _{} ^{} ** ** ` ` 标记，写入带上下标的 run。"""
        size = size or self.size
        for tk in TOKEN.split(text):
            if not tk:
                continue
            sub = sup = False
            b = bold
            mono = False
            if tk.startswith("_{") and tk.endswith("}"):
                tk, sub = tk[2:-1], True
            elif tk.startswith("^{") and tk.endswith("}"):
                tk, sup = tk[2:-1], True
            elif tk.startswith("**") and tk.endswith("**"):
                tk, b = tk[2:-2], True
            elif tk.startswith("`") and tk.endswith("`"):
                tk, mono = tk[1:-1], True
            r = par.add_run(tk)
            r.font.size = Pt(size)
            r.bold = b
            r.italic = italic
            r.font.subscript = sub
            r.font.superscript = sup
            r.font.name = "Consolas" if mono else "Times New Roman"
            r._element.get_or_add_rPr().get_or_add_rFonts().set(
                qn("w:eastAsia"), "Consolas" if mono else cn)
        return par

    def P(self, text="", size=None, indent=True, after=0, align=None):
        """正文段（首行缩进两字）。"""
        size = size or self.size
        p = self.doc.add_paragraph()
        p.paragraph_format.space_after = Pt(after)
        if indent:
            p.paragraph_format.first_line_indent = Pt(size * 2)
        if align is not None:
            p.alignment = align
        if text:
            self.rich(p, text, size=size)
        return p

    def F(self, text, size=11, sp=1.5):
        """居中公式行。长公式按「公式→代入→中间值→结果」拆成多行调用。"""
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(sp)
        p.paragraph_format.space_after = Pt(sp)
        self.rich(p, text, size=size)
        return p

    def H(self, text, size=12.5, before=6, after=3):
        """小标题，keep_with_next 防止落在页末。"""
        p = self.doc.add_paragraph()
        p.paragraph_format.space_before = Pt(before)
        p.paragraph_format.space_after = Pt(after)
        p.paragraph_format.keep_with_next = True
        self.rich(p, text, size=size, bold=True, cn="黑体")
        return p

    def CAP(self, text, size=10, after=8):
        """图/表题，居中。"""
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(after)
        self.rich(p, text, size=size)
        return p

    def fig(self, path, width=7.2, caption=""):
        """单图；图片段落 keep_with_next 保证图注同页。"""
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(4)
        p.paragraph_format.space_after = Pt(1)
        p.paragraph_format.keep_with_next = True
        p.add_run().add_picture(path, width=Cm(width))
        if caption:
            self.CAP(caption, after=4)
        return p

    def figs_row(self, items, caption=""):
        """多图并排省版面：items = [(path, width_cm), ...]，共用一行图注。"""
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(4)
        p.paragraph_format.space_after = Pt(1)
        p.paragraph_format.keep_with_next = True
        for i, (path, width) in enumerate(items):
            if i:
                p.add_run("  ")
            p.add_run().add_picture(path, width=Cm(width))
        if caption:
            self.CAP(caption, after=4)
        return p

    def table(self, headers, rows, widths=None, caption=None, note=None, fsize=10.5):
        """仅在用户明确要表格时使用；默认写法是零表格、公式逐点展开。"""
        if caption:
            p = self.doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(8)
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.keep_with_next = True
            self.rich(p, caption, size=10.5, bold=True, cn="黑体")
        t = self.doc.add_table(rows=1, cols=len(headers))
        t.style = "Table Grid"
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        for i, h in enumerate(headers):
            c = t.rows[0].cells[i]
            c.text = ""
            pr = c.paragraphs[0]
            pr.alignment = WD_ALIGN_PARAGRAPH.CENTER
            self.rich(pr, h, size=fsize, bold=True, cn="黑体")
            self._shade(c, "F2F5F9")
        for row in rows:
            cells = t.add_row().cells
            for i, v in enumerate(row):
                cells[i].text = ""
                pr = cells[i].paragraphs[0]
                pr.alignment = WD_ALIGN_PARAGRAPH.CENTER
                self.rich(pr, str(v), size=fsize)
        if widths:
            t.autofit = False
            for i, w in enumerate(widths):
                for r in t.rows:
                    r.cells[i].width = Cm(w)
        for ri, r in enumerate(t.rows):
            trPr = r._tr.get_or_add_trPr()
            trPr.append(OxmlElement("w:cantSplit"))
            if ri == 0:
                trPr.append(OxmlElement("w:tblHeader"))
            if ri < len(t.rows) - 1:
                for c in r.cells:
                    for pp in c.paragraphs:
                        pp.paragraph_format.keep_with_next = True
        if note:
            self.rich(self.doc.add_paragraph(), note, size=9.5)
        return t

    @staticmethod
    def _shade(cell, hexcolor):
        tcPr = cell._tc.get_or_add_tcPr()
        sh = OxmlElement("w:shd")
        sh.set(qn("w:val"), "clear")
        sh.set(qn("w:color"), "auto")
        sh.set(qn("w:fill"), hexcolor)
        tcPr.append(sh)

    def page_break(self):
        self.doc.add_page_break()

    def save(self, path):
        """文件被预览/Word 占用时自动另存，返回实际写入的路径。"""
        try:
            self.doc.save(path)
            return path
        except PermissionError:
            root, ext = os.path.splitext(path)
            alt = root + "_new" + ext
            self.doc.save(alt)
            print("[warn] 原文件被占用，已另存为：" + alt)
            return alt


if __name__ == "__main__":
    out = os.path.join(os.path.dirname(os.path.abspath(__file__)), "_selfcheck.docx")
    r = Report(title="自检示例——实验报告骨架", subtitle="数据处理")
    r.H("一、理论值计算")
    r.P("由欧姆定律逐点计算测量值：")
    r.F("R_{1} = 1000×4.536/8.907 = 509.26 Ω")
    r.F("R̄ = 509.04 Ω，  s = √[Σ(R_{i}−R̄)^{2}/(n−1)] = √(2.49/7) = 0.60 Ω")
    r.H("二、现象与结论")
    r.P("U–I 曲线为过原点直线，r = 0.999995，说明该电阻为线性电阻。")
    actual = r.save(out)
    print("selfcheck ok ->", actual)
