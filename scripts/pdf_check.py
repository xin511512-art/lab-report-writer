# -*- coding: utf-8 -*-
"""Word -> PDF -> 逐页渲染 + 填充度统计，用于页数迭代与排版目检。

用法：
    python pdf_check.py <report.docx> [--dpi 120] [--outdir DIR]
    python pdf_check.py <report.docx> --no-render        # 只看页数
    python pdf_check.py <report.docx> --clean            # 目检完后删除临时文件
    python pdf_check.py <report.docx> --kill-orphans     # 清理残留无窗口 WINWORD
    python pdf_check.py --pdf <已导出的.pdf>             # 无 Word/无 LibreOffice 时直接校验现成 PDF

导出方式自动降级，跨平台可用：
    1. Word COM（Windows + 已装 Word + pywin32）
    2. LibreOffice headless（macOS / Linux / 无 Word 的 Windows）
    3. 都没有时提示手动导出 PDF，再用 --pdf 参数校验

输出示例：
    pages = 3
      page 1  ymax=710/842  lines=41  fill=89%
      page 2  ymax=617/842  lines=32  fill=76%
      page 3  ymax=508/842  lines=19  fill=60%   <- 半页左右

ymax 700+ 表示写满；480~545 约占半页；末页只剩几行时应继续压缩文字。
"""
import argparse
import os
import shutil
import subprocess
import sys

TOP = 88.0
USABLE = 785.0


def _pdf_pages(pdf):
    """跨平台地从 PDF 读页数。"""
    try:
        import pymupdf
    except ImportError:
        try:
            import fitz as pymupdf
        except ImportError:
            return None
    d = pymupdf.open(pdf)
    n = d.page_count
    d.close()
    return n


def _export_word(docx, pdf):
    """方式 1：Windows Word COM。返回页数，不可用返回 None。"""
    try:
        import win32com.client
        import pythoncom
    except ImportError:
        return None
    try:
        pythoncom.CoInitialize()
        w = win32com.client.DispatchEx("Word.Application")
        w.Visible = False
        try:
            d = w.Documents.Open(os.path.abspath(docx), False, True)
            if os.path.exists(pdf):
                os.remove(pdf)
            d.SaveAs(os.path.abspath(pdf), FileFormat=17)
            n = d.ComputeStatistics(2)
            d.Close(0)
            return n
        finally:
            w.Quit()
    except Exception as e:
        print("[info] Word COM 不可用（%s），尝试 LibreOffice" % type(e).__name__)
        return None


def _export_libreoffice(docx, pdf):
    """方式 2：LibreOffice headless。返回页数，不可用返回 None。"""
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    if not exe:
        # macOS 应用包内的默认位置
        for p in ("/Applications/LibreOffice.app/Contents/MacOS/soffice",
                  "/usr/bin/soffice", "/usr/local/bin/soffice"):
            if os.path.exists(p):
                exe = p
                break
    if not exe:
        return None
    outdir = os.path.dirname(os.path.abspath(pdf))
    os.makedirs(outdir, exist_ok=True)
    cmd = [exe, "--headless", "--norestore", "--convert-to", "pdf",
           "--outdir", outdir, os.path.abspath(docx)]
    try:
        r = subprocess.run(cmd, capture_output=True, text=True, timeout=120)
    except (OSError, subprocess.TimeoutExpired) as e:
        print("[info] LibreOffice 转换失败（%s）" % type(e).__name__)
        return None
    produced = os.path.join(
        outdir, os.path.splitext(os.path.basename(docx))[0] + ".pdf")
    if not os.path.exists(produced):
        print("[info] LibreOffice 未产出 PDF：" + (r.stderr or "")[:200])
        return None
    if os.path.exists(pdf):
        os.remove(pdf)
    os.replace(produced, pdf)
    print("[info] 已用 LibreOffice 导出 PDF（页数以 PDF 为准）")
    return _pdf_pages(pdf)


def export_pdf(docx, pdf):
    """按 Word COM -> LibreOffice 顺序降级；都失败则给出可操作提示并退出。"""
    n = _export_word(docx, pdf)
    if n is not None:
        return n
    n = _export_libreoffice(docx, pdf)
    if n is not None:
        return n
    print("[error] 本机既没有可用的 Word COM，也没有 LibreOffice。")
    print("        任选其一：① 安装 LibreOffice；② 用 Word/WPS 手动另存为 PDF；")
    print("        然后用  python pdf_check.py --pdf <导出的.pdf>  直接校验页数与排版。")
    sys.exit(2)


def render(pdf, outdir, dpi):
    try:
        import pymupdf
    except ImportError:
        try:
            import fitz as pymupdf
        except ImportError:
            print("[error] 缺少 pymupdf（pip install --no-deps pymupdf）")
            sys.exit(2)
    d = pymupdf.open(pdf)
    for i, p in enumerate(d):
        p.get_pixmap(dpi=dpi).save(os.path.join(outdir, "pg%d.png" % (i + 1)))
        blocks = p.get_text("blocks")
        ymax = max((x[3] for x in blocks), default=0)
        lines = len([ln for x in blocks for ln in x[4].split("\n") if ln.strip()])
        fill = max(0.0, min(1.0, (ymax - TOP) / (USABLE - TOP))) * 100
        print("  page %d  ymax=%.0f/842  lines=%d  fill=%.0f%%" %
              (i + 1, ymax, lines, fill))
    n = d.page_count
    d.close()
    return n


def kill_orphans():
    """只清理无窗口的 WINWORD，避免误杀用户正在编辑的文档；非 Windows 直接跳过。"""
    if os.name != "nt" or not shutil.which("powershell"):
        print("[info] 非 Windows 环境，跳过 WINWORD 清理")
        return
    cmd = ('Get-Process WINWORD -ErrorAction SilentlyContinue | '
           "Where-Object { $_.MainWindowTitle -eq \"\" } | Stop-Process -Force")
    subprocess.run(["powershell", "-NoProfile", "-Command", cmd],
                   capture_output=True, text=True)
    print("[info] 已尝试清理残留 WINWORD 进程")


def clean(outdir, pdf, pngs):
    for name in pngs:
        try:
            os.remove(os.path.join(outdir, name))
        except OSError:
            pass
    try:
        os.remove(pdf)
    except OSError:
        pass
    try:
        os.rmdir(outdir)
    except OSError:
        pass
    print("[info] 已清理临时预览文件")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("docx", nargs="?", help="待校验的 .docx")
    ap.add_argument("--pdf", default=None, help="直接校验已导出的 PDF，跳过转换")
    ap.add_argument("--dpi", type=int, default=120)
    ap.add_argument("--outdir", default=None)
    ap.add_argument("--no-render", action="store_true")
    ap.add_argument("--clean", action="store_true")
    ap.add_argument("--kill-orphans", action="store_true")
    a = ap.parse_args()

    if a.pdf:
        pdf = os.path.abspath(a.pdf)
        if not os.path.exists(pdf):
            print("[error] 找不到 PDF：" + pdf)
            sys.exit(2)
        docx = None
        outdir = a.outdir or os.path.join(os.path.dirname(pdf), "_preview")
    else:
        if not a.docx:
            ap.error("需要 <report.docx> 或 --pdf <file.pdf>")
        docx = os.path.abspath(a.docx)
        if not os.path.exists(docx):
            print("[error] 找不到文件：" + docx)
            sys.exit(2)
        outdir = a.outdir or os.path.join(os.path.dirname(docx), "_preview")
        pdf = os.path.join(outdir, "preview.pdf")
    os.makedirs(outdir, exist_ok=True)

    try:
        if docx is not None:
            n = export_pdf(docx, pdf)
        else:
            n = _pdf_pages(pdf) or 0
        print("pages =", n)
        if not a.no_render:
            render(pdf, outdir, a.dpi)
            print("[info] 预览图在：" + outdir)
            print("[info] 目检后用 --clean 清理，交付时只保留 .docx 与正式曲线图")
    finally:
        if a.kill_orphans:
            kill_orphans()
        if a.clean and docx is not None:
            pngs = [f for f in os.listdir(outdir) if f.startswith("pg") and f.endswith(".png")]
            clean(outdir, pdf, pngs)


if __name__ == "__main__":
    main()
