# 环境与工具坑（WorkBuddy 实测）

## 一、依赖安装

Python 3.9+。完整依赖清单（按用途）：

| 用途 | 包 |
|---|---|
| 生成 Word | `python-docx`（依赖 `lxml`） |
| 画曲线 | `matplotlib`、`numpy` |
| 裁剪放大手写表 | `Pillow` |
| PDF 逐页校验 | `pymupdf`（旧版叫 `fitz`） |
| Word→PDF（仅 Windows） | `pywin32` |

```bash
python -m pip install python-docx matplotlib numpy Pillow pymupdf
python -c "import docx, matplotlib, numpy, PIL, pymupdf; print('core ok')"
```

部分环境下 `pip install` 整包会因沙箱策略被拒，用 `--no-deps` 单独装本体即可（其余依赖通常已存在）：

```bash
python -m pip install --no-deps python-docx typing_extensions
python -m pip install --no-deps pymupdf
python -m pip install --no-deps pywin32   # 仅 Windows 需要
```

若 `python-docx` 正常但报 `lxml` 问题，先确认 `import lxml` 是否可用，不要盲目重装整包覆盖它。

## 二、matplotlib 中文图

```python
import matplotlib
matplotlib.use("Agg")            # 无 GUI 环境必须先设
import matplotlib.pyplot as plt
plt.rcParams.update({
    "font.sans-serif": ["SimHei"],
    "axes.unicode_minus": False,  # 否则负号显示为方块
    "font.size": 12,
    "xtick.direction": "in", "ytick.direction": "in",
    "xtick.top": True, "ytick.right": True,
    "savefig.dpi": 300,
})
```

- 缩到 6.6～7.2 cm 宽放进 Word 时，把 `font.size` 提到 13、坐标轴标签 12、标注 10～11，并**去掉图例**改用图注说明，否则刻度数字看不清
- 标注框放在曲线左上/右下的空白区，避免遮挡数据点与虚线；出图后用图像查看工具放大裁剪目检
- 图内不放 `set_title()`，标题统一写进 Word 图注

## 三、Word 文档生成（python-docx）

- 中文需同时设 `font.name = 'Times New Roman'` 与 `rPr.rFonts.set(qn('w:eastAsia'), '宋体')`；标题用「黑体」
- 上下标用 `run.font.subscript / superscript`；用 `_{…}` / `^{…}` 标记 + 正则切分生成富文本最省事
- 表格固定列宽前设 `t.autofit = False`，并逐行设 `cell.width = Cm(w)`
- 防跨页：行 `w:cantSplit`、表头 `w:tblHeader`、表题与图注 `keep_with_next`

## 四、Word → PDF 导出与进程清理（最容易卡住的一步）

优先用 `pywin32` 的 `DispatchEx`（新实例，不干扰用户已打开的 Word）：

```python
import win32com.client, pythoncom, os
pythoncom.CoInitialize()
w = win32com.client.DispatchEx("Word.Application")
w.Visible = False
d = w.Documents.Open(docx_path, False, True)   # ReadOnly=True
if os.path.exists(pdf_path): os.remove(pdf_path)
d.SaveAs(pdf_path, FileFormat=17)              # 17 = wdFormatPDF
n = d.ComputeStatistics(2)                    # 2 = wdStatisticPages
d.Close(0); w.Quit()
print("pages =", n)
```

等价的 PowerShell 方案：

```powershell
$w = New-Object -ComObject Word.Application; $w.Visible = $false
$d = $w.Documents.Open($docx, $false, $true)
$d.SaveAs([ref]$pdf, [ref]17); $n = $d.ComputeStatistics(2)
$d.Close(0); $w.Quit()
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($d) | Out-Null
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($w) | Out-Null
[GC]::Collect()
Get-Process WINWORD -ErrorAction SilentlyContinue |
  Where-Object { $_.MainWindowTitle -eq "" } | Stop-Process -Force
```

**坑与对策**
- 残留的无窗口 `WINWORD` 进程会锁住 `.docx`，导致重新生成时「文件被占用」。导出后务必 `Quit()`，必要时只清理 `MainWindowTitle` 为空的进程（不要误杀用户正在编辑的 Word 窗口）
- 若文件仍被预览面板占用且无法覆盖，**另存新文件名**（如 `…_两页版.docx`），并在回复里说明旧文件未覆盖
- 换文件名时可用 `sed "s/原名.docx/新名.docx/" mkdoc.py > mkdoc_new.py && python mkdoc_new.py`

## 五、PDF 逐页校验

```python
import pymupdf   # 旧版本用 import fitz
d = pymupdf.open("preview.pdf")
for i, p in enumerate(d):
    p.get_pixmap(dpi=120).save(f"pg{i+1}.png")
    blocks = p.get_text("blocks")
    print(i+1, "ymax=%.0f/842" % max(x[3] for x in blocks),
          "lines=", len([l for x in blocks for l in x[4].split("\n") if l.strip()]))
```

- A4 页高 842 pt，正文可用到 y≈785；`ymax` 700+ 表示写满，480～545 约占半页
- 局部放大检查并排图：`p.get_pixmap(dpi=260, clip=pymupdf.Rect(x0, y0+40, x1, y0+280))`
- 交付前删掉 `pg*.png`、`preview*.pdf`、`crop_*.png` 等临时文件，只保留 `.docx` 与正式曲线图

## 六、抄录手写数据

`ViewImage` 对模糊手写数字容易读错。用 PIL 裁剪放大后再读：

```python
from PIL import Image
im = Image.open(path)
im.crop((x1, y1, x2, y2)).resize((w*2, h*2)).save("crop.png")
```

裁剪坐标按原图尺寸估计，一次不清晰就调整区域重裁；**原样抄录，不要用理论值反推补齐看不清的数字**。表头括号里的元件值（Rb、Re）尤其要放大确认。

## 七、路径与编码

- 脚本一律 `# -*- coding: utf-8 -*-`，文件用 UTF-8 读写
- Windows 中文路径在 Bash heredoc 与 Python 字符串中都能用；工具参数优先用绝对路径
- `present_files` 交付时传绝对路径数组，并把 `.docx` 放第一位

## 八、分发给他人 / 非 Windows 环境

skill 包内**不含任何本机绝对路径**，可直接整体复制。别人只需要注意三点：

**1. 字体**：`plot_fig.py` 的 `setup()` 已内置 Windows / macOS / Linux 字体回退（SimHei → 微软雅黑/宋体 → PingFang SC → Noto Sans CJK SC）。若目标机器一个中文字体都没有，图上中文会变方块，按脚本打印的警告装一款字体即可。Word 里的「宋体/黑体/Times New Roman」由 Office 自动替换，一般不影响排版。

**2. Word→PDF（唯一有平台差异的一步）**：`pdf_check.py` 自动按以下顺序降级，无需改代码：

| 优先级 | 环境 | 方式 |
|---|---|---|
| 1 | Windows + 已装 Word | `pywin32` 的 `DispatchEx("Word.Application")` |
| 2 | macOS / Linux / 无 Word | LibreOffice `soffice --headless --convert-to pdf` |
| 3 | 两者都没有 | 用 Word/WPS 手动另存为 PDF，再跑 `python pdf_check.py --pdf report.pdf` |

macOS 装 LibreOffice：`brew install --cask libreoffice`；Linux：`sudo apt install libreoffice`。
注意：LibreOffice 与 Word 的分页可能有 1～2 行差异，页数以 PDF 为准，最终统一用 PDF 校验。

**3. 不需要的东西**：`pywin32`、`--kill-orphans`、PowerShell 进程清理在非 Windows 上会自动跳过，不用管；`scripts/` 里的 4 个脚本都是相对路径 + 命令行参数，硬编码到别人机器上不会失效。

**自检方式**（拿到包后建议先跑一遍）：

```bash
python scripts/docx_builder.py     # 生成 _selfcheck.docx
python scripts/plot_fig.py         # 生成 _selfcheck_*.png，目检中文与负号
python scripts/pdf_check.py _selfcheck.docx   # 报页数与每页填充度
```
