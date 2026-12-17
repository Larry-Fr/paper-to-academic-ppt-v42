---
name: paper-to-academic-ppt
description: >-
  Convert a research paper or scientific material into an editable academic
  presentation (.pptx) with a real narrative main line, one page-level claim
  per slide, figure/table evidence mapping back to the paper, separate speaker
  notes, and rendered PDF/PNG previews. Trigger when the user asks to turn a
  paper into slides — "论文转PPT", "学术汇报", "make slides from this paper",
  "academic presentation", "organize this paper into a deck", "讲稿", "把这篇
  论文做成幻灯片" — or when /input/case.json plus a paper PDF are present.
---

# 论文转学术 PPT（v4.3 证据驱动的组会汇报）

## 前置约定与禁止行为
- 执行前必读同目录 `FORMAT.md`；脚本默认位于 `/skills/weekly-skill/scripts/paper_ppt_tool.py`（下文 `<skill_dir>` 为实际安装目录）；临时文件放 `/app/work`，最终产物放 `/app/output/`（始终以 `/input/case.json` 与原件为最高依据）。
- **禁止行为**：禁止按论文段落切块搬运；禁止编造论文不存在的图/表号或未报告数据；禁止把示意图当实验数据或把他人工作当本文结论；禁止覆盖模板母版、拉伸图片或篡改保留页；禁止将页面正文复读当讲稿；禁止在 `result.json` 混入 `$schema`/`$defs`/`allOf` 等 Schema 元键；禁止未渲染谎报 `success` 或无理由空标 `partial`。

## 步骤 1：定位材料与任务约束
- **交付要求**：运行 `python3 <skill_dir>/scripts/paper_ppt_tool.py inspect --input /input --work /app/work`，一步获取 `case_id`、受众/时长/`max_slides`、动态 `output_contract`（含 `allOf`/`$defs`）必填键、带 `[Page N]` 页标的 `/app/work/paper_text.txt`、中英文 `Fig./Table/图/表` 白名单、模板母版 Layout 与缺字体清单，以及（如有）`starting_deck` 复合基线。
- **事实边界**：若环境已提供专用 PDF 解析 Skill 可优先复用；论文原图优先用 `pdfimages -png` 或 `pdftoppm -png -r 150` + Pillow 裁剪，公式若提取乱码则从渲染页裁图贴入（标 `derived`）；有 `starting_deck` 或 `preserve_slides` 判 `edit`，否则 `generate`。
- **异常处理**：检测到 `any_pdf_scanned`（扫描件 PDF）时调用环境 OCR 或在 `uncertainty` 披露局限，严禁猜数。

## 步骤 2：围绕听众的问题组织证据，用 `python-pptx` 成稿
- 先让每个 `required_questions` 有落点。沿“问题 → 机制 → 证据 → 结果 → 局限”选页，把核心贡献与必需机制、支撑图表配对，无需另交大纲。页数紧时合并背景和重复结果，保留改变结论的反例。
- 按论文主张取舍。方法论文沿原架构图走一遍典型单元，从输入、各子层的变换到输出，讲清信息如何传递、如何加工。不能只讲最出名的模块。用同设置对照或消融区分整套方案与单个设计的贡献。机制论文区分观察与因果，指出对照排除了哪种解释。资源或综述交代覆盖范围、验证或分歧，别把被引研究写成作者实验。
- 结果页用带条件的结论作标题。选能回答问题的原图面板或表格行，保留坐标、单位、图例和必要对照，页内短标原图表号与页码。讲稿先指明看哪里，再解释为何支持结论、何时不成立。
  - `generate` 模式：用目标模板母版与真实 Layout 构建 `/app/output/slides.pptx`（清样板页同步 `drop_rel`）。每页 1 句 `claim`、3~5 条短要点、原生 `add_table` 可编辑表格或等比图（禁用填满裁切），配 80~150 字独立备注，含过渡与追问。中文显式设东亚字体 `a:ea`。
  - `edit` 模式：基于 `starting_deck` 原地编辑或追加，严守 `preserve_slides`（文本、图、表、隐藏状态与备注零篡改）与 `max_slides`，逐页记录 `change_records`。
  - 落盘 `/app/output/result.json`（优先严格服从 `output_contract` 顶层字段，缺省时按 `FORMAT.md` 核心键与四要素 `evidence_map` 输出）。
- **事实边界**：保留原始数值、有效位、单位与限定词；差值写明比较对象与相对变化率、百分点或原量表分差；原文客观未报告项标注 `"未报告"` 并登记 `uncertainty`（**主成品与渲染完整时仍标 `"success"`，切勿无谓自降 `partial`**）。
- **异常处理**：缺图或不可取数时写诚实占位说明并标 `missing_or_unextractable` + `needs_review`；缺字体时选用系统可用替代字体并记入 `rendering` / `uncertainty`。

## 步骤 3：一键渲染、回填与确定性审计（≤2 轮）
- **交付要求**：运行 `python3 <skill_dir>/scripts/paper_ppt_tool.py audit --input /input --output /app/output --work /app/work --sync-rendering`；脚本自动清理旧预览、执行 `soffice`→PDF + `pdftoppm`→PNG、一次回填 `rendering` 至 `result.json`，并核验 `.pptx` 可打开、页数上限、契约必填键、Schema 无污染、保留页未损、PNG 非损坏以及三方页数一致。
- 题面禁止 `rendering` 或另定其结构时才省略 `--sync-rendering`，按报告填写允许的字段。可选项和互斥分支以原契约为准，勿为消除提示添加禁用字段。
- **事实边界**：仅当退出码非 0（存在 `[ERROR]`）时定向修复并重跑，**最多 2 轮**；`[WARN]`（图/表白名单复核、近空白 PNG、PDF 疑似截断、密文本、缺备注、缺 `a:ea`、未复现数值等）作核对提示，不阻断也不强制返工。
- **异常处理**：环境缺渲染器或 2 轮后仍存在阻塞局限时，诚实标 `status="partial"` 并保证 `uncertainty` 或 `limits` 非空后立即落盘。

## 步骤 4：聚焦语义复核与预算收口
- 确认 `audit_report.json` 无阻塞错误，复核相关提示。按 `evidence_map` 的四要素从关键结论回查原表行、图注或原句，`sources` 含论文路径。核对主体、对照、数据划分、指标方向和单位。用另一配置或任务中最不利的一行检验主张。若优势反转或伴随代价，把条件和数值写回同页，别把整机收益归给单个模块。未做对照就明说，保留样本量、相关性等限定。
- **事实边界**：纯文本环境不依赖肉眼看图，以确定性审计结果为准；尽早保存可用产物，单案控制在 **≤45 次请求、≤600 秒**安全预算内完成（官方硬限 64 请求 / 900 秒）。
