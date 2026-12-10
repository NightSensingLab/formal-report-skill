# formal-report-skill

一套用于 **Antigravity**（及兼容 `SKILL.md` 的 AI Agent）的**中文正式报告规范化生成 Skill**，通过确定性 Python 排版引擎 + Microsoft Word COM 后处理，一键生成格式高度统一、可直接交付的 `.docx` 与 `.pdf` 报告文档。

> A standardized formal Chinese report generator skill (`.docx` / `.pdf`) featuring strict A4 typography, SimSun + Times New Roman dual-font XML mapping, three-line tables, native editable Word OMML equations, clean text-only covers, auto-updated TOC, and `N / Total` pagination.

---

## 效果预览

<table>
  <tr>
    <td align="center" width="50%">
      <img src="assets/preview_01_cover.png" alt="封面页预览" width="100%"/><br/>
      <sub>封面页：纯文字端庄布局，无多余装饰图案</sub>
    </td>
    <td align="center" width="50%">
      <img src="assets/preview_02_toc.png" alt="目录页预览" width="100%"/><br/>
      <sub>目录页：Word 原生域自动刷新，纯黑统一字体</sub>
    </td>
  </tr>
  <tr>
    <td align="center" width="50%">
      <img src="assets/preview_03_body_math.png" alt="正文与公式预览" width="100%"/><br/>
      <sub>正文与公式：1.2 倍行距、首行缩进、原生 OMML 居中公式与右侧编号</sub>
    </td>
    <td align="center" width="50%">
      <img src="assets/preview_04_table_figure.png" alt="三线表与图表预览" width="100%"/><br/>
      <sub>三线表与统计图：浅灰表头、白底表体、五号表题图题、页脚右侧 N/Total</sub>
    </td>
  </tr>
</table>

---

## 核心排版规范

| 维度 | 规范细则 |
| :--- | :--- |
| **纸张与页边距** | A4 纵向（`21.0 × 29.7 cm`），常规页边距（上/下 `2.54 cm`，左/右 `3.18 cm`） |
| **文字配色** | 全文正文、各级标题、图表标题、表格文字、公式、页眉页脚统一**纯黑色（`#000000`）**；数据统计图本身配色不限 |
| **正文字体与段落** | 中文**宋体** + 英文/数字 **Times New Roman**，小四（`12 pt`），`1.2` 倍行距，首行缩进 2 字符，两端对齐 |
| **各级标题** | **黑体加粗** + **Times New Roman**，纯黑左对齐，多级数字编号（`1` / `1.1` / `1.1.1`）：一级三号（`16 pt`）、二级四号（`14 pt`）、三级小四（`12 pt`） |
| **严格禁止项** | 严禁在标题与正文之间或章节之间插入横线分隔符（`---` 等）、Emoji、装饰符号或彩色色块 |
| **三线表** | 顶线/底线 `1.5 pt`、表头下框线 `0.75 pt`、无竖线及内部横线；表头浅灰填充（`#EDEDED`）加粗并跨页重复，表体纯白底（`#FFFFFF`），五号字（`10.5 pt`）；表题五号居中于表上方 |
| **图表与公式** | 图题五号居中于图下方；公式采用 Word 原生可编辑 OMML（`<m:oMath>`）居中排版，右侧右对齐连续编号 `(1)`、`(2)` |
| **封面页** | 纯文字简洁布局（左上角选填编号、中部居中大标题及副标题、底部居中落款单位/撰写人/日期），无页眉页脚；用户未提供的字段自动省略，不留占位符 |
| **目录与页眉页脚** | 默认在封面与正文间独立成节生成目录；正文从第 1 页起算，顶部居中简洁页眉，底部右侧显示 `当前页 / 正文总页数`（如 `1 / 12`） |

---

## 安装到 Antigravity

### 方式一：全局安装（推荐，所有项目与对话均可直接调用）

**Windows (PowerShell)：**

```powershell
git clone https://github.com/NightSensingLab/formal-report-skill.git "$env:USERPROFILE\.gemini\config\skills\formal-report"
```

**macOS / Linux：**

```bash
git clone https://github.com/NightSensingLab/formal-report-skill.git ~/.gemini/config/skills/formal-report
```

### 方式二：单个项目内安装（可随项目提交共享）

```bash
git clone https://github.com/NightSensingLab/formal-report-skill.git .agents/skills/formal-report
```

### 依赖准备

```bash
pip install python-docx lxml pymupdf
# 可选：若需在无 Office MML2OMML.XSL 的环境中使用公式回退渲染或生成图表
pip install matplotlib latex2mathml
```

- **Windows**：安装 Microsoft Word 后即可自动调用 `MML2OMML.XSL` 生成原生可编辑公式，并通过 `finalize_word.ps1` 自动更新目录页码与导出一致版式的 PDF。
- **macOS / Linux**：可借助 Word for Mac 或 LibreOffice（`soffice --headless --convert-to pdf`）导出 PDF。

---

## 独立命令行用法

除了由 AI Agent 自动调用，你也可以直接运行内置脚本从 JSON 规格文件生成报告：

```powershell
# 1. 根据 JSON 规格生成 .docx
python scripts/build_report.py --spec examples/sample_report.json --out report.docx

# 2. (Windows + Word) 自动更新目录与页码，并导出 PDF
powershell -ExecutionPolicy Bypass -File scripts/finalize_word.ps1 -DocxPath report.docx -PdfOut report.pdf

# 3. 渲染 PDF 每一页为 PNG 预览图
python scripts/render_preview.py --pdf report.pdf --out-dir preview_pages --dpi 150
```

---

## 目录结构

```text
formal-report-skill/
├── SKILL.md                     # Agent Skill 主指令（前置询问、排版规范、验收流程）
├── README.md                    # 项目说明文档
├── scripts/
│   ├── build_report.py          # JSON 驱动的 Word 正式报告生成引擎
│   ├── latex_omml.py            # 纯 Python LaTeX -> MathML -> Word OMML 转换器
│   ├── finalize_word.ps1        # Word COM 自动刷新目录/页码与 PDF 导出脚本
│   └── render_preview.py        # 基于 PyMuPDF 的 PDF 逐页转图验收脚本
├── examples/
│   └── sample_report.json       # 完整报告 JSON 示例
└── assets/
    ├── preview_01_cover.png
    ├── preview_02_toc.png
    ├── preview_03_body_math.png
    └── preview_04_table_figure.png
```
