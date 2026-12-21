# 成品排版与自检标准（Word / Excel）

> 目标：先保证**内容正确**，再让读者**一眼看见重点**。观感不是花哨，而是：层级清楚、行宽行高合适、不溢出、不压扁、红线真红、表头跨页还在。
> 本文件配套工具：`bidding_assistant_audit`（只读、启发式结构/版式扫描）。工具查不到的，靠回读、渲染与人工比对。

---

## 一、交付前质量闸门（固定顺序）

1. **内容闸门**：原文出处可核；数字跨文件一致（限价、保证金、工期、比例、日期）；矛盾全部进《待澄清问题》；独立复核差异已回原文；无编造。
2. **机械扫描**：`bidding_assistant_audit({ paths: [Word绝对路径, Excel绝对路径] })`。
   - `error`：必须修复，直到 0；`warn`：逐条判断，该修就修；`info`：提示。
   - 结果里的 `files[].issues[].code` 用于定位问题类型；每条有中文说明；`files[].metrics` 是测得的事实（字号、行高、表头重复数等）。
3. **回读/渲染**：有渲染通道（LibreOffice Kit、office-render）时转图抽查重点页与最宽表格；没有时明确说明“只做了结构与启发式检查，未逐页目视”。
4. **修复后重跑**，把结果与改动写入《复查记录》。不要一次自检后就交付旧文件。
5. 工具的判定是**启发式**：不能证明事实正确，也不能替代逐页目视与原文字句校对。对外别写“已证明完全正确”。
6. **工具阈值是底线告警，不是规范本身**：如 Word 主字号 <9.5pt 才提醒（规范正文 10.5–12pt）、Excel 字号 <9pt 才提醒（规范正文 10pt）。按本规范从严；**若招标文件/用户模板另有强制格式（如指定字号、行距），以招标要求为准**，工具默认阈值的提醒可在《复查记录》写明“按招标第 X 条不适用”。

常用 issue code 与修法：

| code | 含义 | 怎么修 |
|---|---|---|
| `markup_residue` | 成品里残留 `**` / `@@` | 生成时拆成真实 run 格式；改后重读全文确认 0 |
| `placeholder_text` | 有 TODO/待补充/XXX/单击此处等 | 逐处替换为真实内容；确实属于引用则确认保留 |
| `external_reference` | Word 出现“详见 Excel” | 把 Excel 要点写回 Word，报告自包含 |
| `no_heading_styles` | 没有 Heading 层级 | 用 Heading 1–3 / 标题样式，不要手工加粗放大当标题 |
| `body_font_too_small` | 主字号 <9.5pt 且占比高 | 正文 10.5–12pt；表格 8.5–9.5pt；脚注可 8–9pt |
| `no_red_emphasis` / `no_bold_emphasis` | 未检测到红色加粗 / 加粗 | 红线用 `C00000` 加粗；关键数值、结论适度加粗（别通篇） |
| `tight_line_spacing` | 行距中位 <1.12 | 1.25–1.5 倍或固定值 28.8pt（公文） |
| `table_too_wide` | 表格网格总宽 > 版心 103% | 缩列宽、缩小字号、横排或分表 |
| `table_header_not_repeated` | 长表（≥6 行）首行无 `tblHeader` | 表头行属性加 `w:tblHeader` |
| `table_layout_not_fixed` | ≥4 列表未 `tblLayout=fixed` | 同时设 tblLayout、tblW、列宽、单元格宽 |
| `table_header_plain` | 表头无底纹也无加粗 | 深蓝底白字加粗（或至少加粗） |
| `margins_too_small` | 页边距过小 | 四边 ≥1.5cm；A4 常用上2.4/下2.2/左右2.2/2.0 |
| `no_page_number_field` | 页眉页脚无 PAGE 域 | 页脚插入 PAGE 域（“第 X 页 共 Y 页”更好） |
| `tracked_changes` | 有修订标记 | 接受/拒绝修订后交付 |
| `column_width_out_of_range` | Excel 已用列宽 <6 或 >42 | 按内容重设 6–42；长文换行并加行高 |
| `row_height_missing_for_wrap` | 换行文本没设行高 | 按下面公式逐行设 `height`；合并行单独处理 |
| `row_height_too_small` | 行高低估约 >10% | 回渲染确认，按公式重算 |
| `rows_missing_explicit_height` | 有行没写 `ht` | 所有有内容的行都显式设行高（含标题/说明/表头） |
| `freeze_panes_missing` | 没冻结窗格 | 冻结表头下一行，如 `A5` |
| `header_style_missing` | 前 15 行未识别到明显表头 | 表头深蓝底白字加粗（≥2 个单元格同风格） |
| `sheet_font_small` | 有 <9pt 单元格 | 正文统一 10pt，小字≥9pt |
| `cell_error_value` / `formula_error` | `#REF!`、`#DIV/0!` 等 | 修公式/引用；交付前全部重算确认 |

---

## 二、Word 排版标准（python-docx 或 office_write_docx 均可）

### 2.1 基本版式

- A4 纵向；页边距：上 2.4／下 2.2／左 2.2／右 2.0 cm（不小于 1.5cm）；正文可用中文宋体 10.5–12pt（西文可配 Arial/Calibri）；行距 1.25–1.5 倍（约 1.35 合适）；较长正文段落首行缩进 2 字符。
- 标题层级清晰：封面标题 22–24pt 黑体加粗；一级标题 15–16pt 黑体加粗、深蓝 `1F3864`、可加下边框；二级 12–13pt 黑体加粗；三级 10.5–11pt 加粗。**用 Heading 样式**（可改其字体颜色），大纲/目录/导航才有效。
- 正文左对齐或两端对齐；行文用短段＋小标题＋表格，不堆整页文字。
- 表格字号 8.5–9.5pt；表内无明显空单元格；表头深蓝底 `1F3864`＋白字加粗；隔行浅灰 `F2F2F2`；边框浅灰。
- 页脚：PAGE 域；长报告可加“第 X 页 共 Y 页”。页眉可放项目名/报告名（小 8–9pt 灰字）。
- 重点颜色最多两种：深蓝（主色）＋深红 `C00000`（风险）。**商务要求/关键数字加粗；废标红线红色加粗**。不要整段红、不要彩虹色；强调比例建议：红线 5–15%、普通加粗 10–20% 以内。

### 2.2 必做结构

- 目录：长报告可用 TOC 域（Word 打开后更新）或手动目录；标题必须用 Heading 样式。
- 章节导航一致，结论在前（结论速览 → 详细分析 → 待澄清 → 复查记录）。每张表有表号与说明，一表只讲一件事。
- 自包含：**不要“详见 Excel/见上表/见附件”**；把要点写进正文；引用原文要标出处（章/条/表/页）。
- 末尾不要留空页；确认无修订、无批注、无占位符与 `**`/`@@` 残留。

### 2.3 关键代码（字形、固定表、表头重复、红色）

```python
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

def set_east_asia(run_or_style, name="宋体"):
    rpr = run_or_style._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts"); rpr.append(rfonts)
    for key in ("w:ascii", "w:hAnsi", "w:eastAsia"):
        rfonts.set(qn(key), name)

# 红色加粗 run
r = p.add_run("未按要求签字盖章的，评标委员会应当否决其投标。")
r.bold = True
r.font.color.rgb = RGBColor(0xC0, 0x00, 0x00)

# 表格：先建表、设 fixed 布局/tblW/列宽，再设表头重复
t = doc.add_table(rows=1, cols=len(widths_cm)); t.style = "Table Grid"; t.autofit = False
tblPr = t._tbl.tblPr
lay = OxmlElement("w:tblLayout"); lay.set(qn("w:type"), "fixed"); tblPr.append(lay)
tw = OxmlElement("w:tblW"); tw.set(qn("w:w"), str(int(sum(widths_cm) * 567))); tw.set(qn("w:type"), "dxa"); tblPr.append(tw)
for i, w in enumerate(widths_cm):
    t.columns[i].width = Cm(w)
    for row in t.rows: row.cells[i].width = Cm(w)
trPr = t.rows[0]._tr.get_or_add_trPr()
# <w:tblHeader/> 重复表头；<w:cantSplit/> 行不跨页
```
```python
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
# 页码域（放在 section.footer 的段落里）
fld = OxmlElement("w:fldSimple"); fld.set(qn("w:instr"), "PAGE")
r = OxmlElement("w:r"); t = OxmlElement("w:t"); t.text = "1"; r.append(t); fld.append(r)
footer_p._p.append(fld)
```

### 2.4 常见返工点

| 现象 | 根因 | 正确做法 |
|---|---|---|
| 设了列宽却不生效 | 只设 cell.width | 同时设 `tblLayout=fixed`、`tblW`、`table.columns[i].width` |
| 跨页表没有表头 | 没写 `tblHeader` | 表头行 `trPr` 加 `w:tblHeader`（长表都要） |
| 中文变了字体 | 只设 font.name | `rFonts` 的 `w:eastAsia` 要设（宋体/黑体等） |
| 红色强调没出现 | 把颜色设在段落或用了纯文本 `@@` | 在 run 上设 `font.color.rgb=C00000` + `bold=True`；别留标记 |
| 页码写死不变 | 直接输入数字 | 插 `PAGE` 域 |
| 临时标记残留 | 嵌套拆分没拆净 | 先拆 `@@` 再拆内部 `**`；回读全文断言为 0 |
| 错别字 | 手打 `\uXXXX` 码点 | 直接写汉字；写完回读，程序化码点要打印核对 |

---

## 三、Excel 排版与自检标准

### 3.1 版面模板

```
第1行  合并标题（深蓝1F3864 底 白字 14pt 粗体，高 34）
第2行  合并项目信息/说明（浅蓝 E7EEF7，9–10pt，高 30）
第3行  使用说明（浅灰 FAFAFA，9–10pt，高 28）
第4行  表头（深蓝 2E5A88 底 白字 10pt 粗体 居中，高 30–32）
第5行  起  分组标题（合并 A:末列，浅蓝 D9E2F3、粗体，高 24）与数据行交替
冻结窗格 = 表头下一行（如 A5）；自动筛选覆盖整张表；打印横向、fitToWidth=1、print_title_rows="4:4"
```

- 清单只能两张表（解析类）：《投标文件清单与响应要点》《废标注意事项》；不要第三张。
- 列宽 6–42（列宽太窄会挤，太宽要横向滚动）；总宽 130–175 字符较舒服。长文本列（“具体要求”“响应动作”“规避动作”）34–42。
- 字体统一“微软雅黑”10pt（标题 14pt）；所有数据单元格 `wrap_text=True`，垂直居中；序号居中，其余左对齐可缩进 1。
- 配色：主标题 `1F3864`、表头 `2E5A88`、分组 `D9E2F3/1F3864`、隔行 `F2F2F2`、否决后果 `FFC7CE` 底 + `9C0006` 字加粗、警告 `FFEB9C` 底 + `9C6500` 字、重点行 `FCE4D6`；边框 `BFBFBF` thin。
- **每一行都要有行高**（`ws.row_dimensions[r].height = ...`）；分组/标题行先 merge 再给固定高度，避免按 A 列宽算出 200pt 的离谱行高。

### 3.2 行高算法（照抄）

```python
import math

def disp_w(s):
    """中文/全角按 2，ASCII 按 1"""
    return sum(2 if ord(c) > 127 else 1 for c in str(s))

def est_height(cells, widths, per_line=13.6, pad=4):
    lines = 1
    for txt, w in zip(cells, widths):
        if txt is None:
            continue
        avail = max((w - 1.0) * 1.06, 3)
        n = sum(max(1, math.ceil(disp_w(part) / avail)) for part in str(txt).split("\n"))
        lines = max(lines, n)
    return max(20, min(409, lines * per_line + pad))

# 调：ws.row_dimensions[r].height = est_height([c.value for c in row], widths)
```
- 合并单元格按合并后的总宽度估；分组行单独固定 24pt；Excel 行高上限 409。
- 写完解 `xl/worksheets/sheetN.xml` 确认每个 `<row>` 有 `ht=`；工具也会报 `rows_missing_explicit_height`。
- 公式要确保计算值不是错误；检查 `#REF!` 等。冻结窗格缺失、表头无样式都会被工具提醒。
- 打印：`ws.page_setup.orientation="landscape"; ws.page_setup.fitToWidth=1; ws.print_title_rows="4:4"; ws.freeze_panes="A5"`；自动筛选 `ws.auto_filter.ref = "A4:I<last>"`。
- 审阅“轻重点”：是否否决项/致命条款用红底红字，重要条款浅橙/加粗，不要让整表都是颜色；只对真正有后果的行强调。

### 3.3 内容自检（Excel）

- 序号连续无重；所有行责任人/状态有值；分组标题与列数一致；没有半截句子、`None`/`nan` 字样或占位符；原文出处列有章条号；关键数字与 Word 一致。
- 表格行高够不够以渲染为准；结构检查只能说明“设置了”，不能证明“看起来正好”。

---

## 四、复查记录模板（放在 Word 报告末尾）

`核对项｜报告写法（结论/数值）｜原文出处（章/条/页）｜复核人/方式｜结论（一致/已改正）`

至少覆盖：最高限价/报价、保证金、投标有效期、服务期/工期、付款比例、资质门槛、业绩人员门槛、废标红线条数、时间节点、编制格式要求、合同风险条款、待澄清矛盾条数。

最后再跑一遍 `bidding_assistant_audit` 并把 `verdict` 与 error/warn 数写进复查记录；若还有未关闭的警告，写明“未改原因”。
