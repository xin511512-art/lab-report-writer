# lab-report-writer

把实验讲义截图和手写数据表，交给 AI 变成能直接提交的中文实验报告章节。

> ⚠️ 这不是一个双击运行的软件，也不是 Word 模板。
> 它是一个 **Agent Skill**：`SKILL.md` 是给 AI 的工作说明书，
> `scripts/` 是 AI 调用的绘图、排版、校验工具。
> 你只需要把文件夹放进 AI 工具的 skill 目录，然后用自然语言下指令。

## 能做什么

- 理论值按讲义公式**逐行代入**计算，每一步可复算
- 数据处理**零表格**：每个数据点一条居中公式，必算均值、标准差、最小二乘
- 自动画规范曲线图（坐标轴、单位、取点标注、中文/上下标），导出 PDF 逐页校验页数
- 误差分析区分系统误差与随机误差，量化归因，异常数据如实说明而不硬凑
- 按你给的页数压缩：「正好两页」「半页写完」「一页半左右」都能收敛

已在「电阻伏安特性研究」「射极跟随器」两个真实实验上完整验证。

## 安装

### WorkBuddy（推荐）

1. 本仓库页面点绿色 **`Code`** → **`Download ZIP`**，解压得到 `lab-report-writer-main/`
2. 把这个文件夹**重命名为 `lab-report-writer`**，整个放进
   `~/.workbuddy/skills/`（Windows：`C:\Users\<用户名>\.workbuddy\skills\`）
   只想某个项目用，就放该项目的 `.workbuddy/skills/`
3. **新开一个对话**即自动生效

### 其他 AI 工具（Claude Code / Cursor 等）

把 `SKILL.md` 内容贴进规则文件或系统提示，`scripts/` 保持相对路径调用即可。
本包不含任何机器专属路径，可直接复制。

## 怎么用

不用记命令，直接说话：

> 「@这几张图 帮我写数据处理与分析，要有理论值计算过程，不要表格多写公式，一页半左右」
> 「顺便写一下实验结论及思考，半页能写完」

也可以显式点名 `用 lab-report-writer`。

## 前置依赖

```bash
python -m pip install python-docx matplotlib numpy Pillow pymupdf
```

PDF 导出按环境自动降级，**无需改代码**：

| 环境 | 方式 |
|---|---|
| Windows + Word | Word COM（另需 `pywin32`） |
| macOS / Linux / 无 Word | LibreOffice headless |
| 都没有 | 手动另存 PDF，跑 `python scripts/pdf_check.py --pdf report.pdf` |

自检：`python scripts/docx_builder.py` 能生成 `_selfcheck.docx` 即环境正常。

## 目录结构

```
SKILL.md                    8 步工作流 + 版式硬约束（AI 读这个）
references/
  workflow.md               讲义要求→章节映射、两个完整案例
  writing_rules.md          误差分析套路、页数压缩配方
  environment.md            依赖、字体、跨平台与常见坑
scripts/
  docx_builder.py           Word 骨架：上下标富文本、公式行、并排图、防跨页
  plot_fig.py               matplotlib 中文曲线模板（字体自动回退）
  pdf_check.py              Word→PDF→逐页渲染 + 填充度统计
  img_crop.py               裁剪放大手写表格，便于精确抄数
```

## 设计约定

- 数据必须**原样抄录**，禁止用理论值反推补齐看不清的数字
- 表头与理论反推矛盾时（如印 100K 实为 250K）要在正文点破
- 压缩页数时只删解释性句子，**不删数字与公式**
- 不替代你判断数据是否合理；异常点如实说明测量条件限制

## 常见问题

- **图上中文是方块**：装一款中文字体（SimHei / 苹方 / Noto Sans CJK SC），脚本会打印警告
- **LibreOffice 与 Word 页数差 1～2 行**：以 PDF 校验结果为准
- **Windows 提示文件被占用**：残留无窗口 WINWORD 进程，跑 `pdf_check.py --kill-orphans`

## License

MIT
