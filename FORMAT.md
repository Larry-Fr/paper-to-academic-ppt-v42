# 输出契约与证据映射规范（FORMAT v4.1）

本文件规定 `/app/output/` 交付清单、动态 `output_contract` 最高优先规则、`result.json` 字段定义与异常判定标准。

---

## 一、交付目录与产物清单（`/app/output/`）

1. **可编辑演示文件**：`slides.pptx`（若 `/input/case.json` 通过 `output_pptx` / `output_filename` 指定文件名则以其为准）。
2. **真实导出预览**：`preview/preview.pdf` 及逐页 `preview/slide-01.png`、`slide-02.png` ...（推荐运行 `paper_ppt_tool.py audit ... --sync-rendering` 自动清理旧预览、调用 LibreOffice + `pdftoppm` 导出、校验 PNG 非空白/非损坏，并一次回填 `result.json` 的 `rendering` 字段，消除两遍重写）。
   - 若环境无渲染器或渲染失败，必须置 `pdf_path: null`、`png_paths: []`、`checked: false`、`status: "partial"`，并在 `uncertainty` 或 `limits` 如实记录原因，**严禁伪造**；若环境已有 `soffice`+`pdftoppm`，严禁借标 `partial` 跳过渲染。
3. **主契约文件**：`/app/output/result.json`（严禁混入 `$schema`、`$id`、`$defs`、`allOf`、`additionalProperties` 等 JSON Schema 元关键字）。

---

## 二、动态 `output_contract` 100% 优先规则

1. `paper_ppt_tool.py inspect` 自动读取 `/input/case.json`（兼容 UTF-8 BOM）中的 `case_id`、`constraints` 与 `output_contract`（兼容 `result_schema` / `expected_output` / `contract`、嵌套 `schema`、`fields`、`required_fields` 以及 JSON Schema `properties` / `required` / `allOf` / `$defs`）。
2. **最高优先级**：若案例提供了 `output_contract`，`/app/output/result.json` 的顶层字段与结构以 `output_contract` **100% 优先**（尤其在 `additionalProperties: false` 场景下，不强行塞入契约未允许的冗余键）；仅当案例未声明自定义契约时，采用下方标准核心键。
3. 无法从输入或运行产物派生的字段置 `null` 或 `"未报告"` 并登记 `uncertainty`，严禁编造取值。

---

## 三、`result.json` 标准字段定义（默认回退结构）

| 字段 | 类型 | 说明与约束 |
| :--- | :--- | :--- |
| `case_id` | `string` | 与 `/input/case.json` 一致 |
| `mode` | `string` | `"generate"`（从论文新建）\| `"edit"`（基于 `starting_deck` 修改/追加） |
| `status` | `string` | `"success"` \| `"partial"` \| `"failed"`（严禁自造状态词） |
| `deck` | `object` | 含 `title`, `audience`, `time_minutes`, `max_slides`, `slide_count_actual`, `main_line`, `template_used`, `starting_deck_used`, `slides[]` |
| `deck.slides[]` | `array` | 每页含 `index`, `role`, `layout`, `title`, `claim`, `bullets[]`, `figures[]`, `notes`, `preserved`（`boolean`） |
| `evidence_map` | `array` | 页级证据映射（四要素规范见下） |
| `rendering` | `object` | 含 `pptx_path`, `pdf_path`, `png_paths[]`, `page_counts`（`pptx`/`pdf`/`png`）, `font_check`（`required_fonts[]`/`missing_fonts[]`）, `renderer_cmd`, `checked` |
| `change_records` | `array` | 每条含 `slide_index`, `action`（`"preserved"`\|`"modified"`\|`"added"`\|`"removed"`）, `what`, `why`, `before_summary`, `after_summary` |
| `sources` | `array` | 实际读取的原始输入文件路径清单（必须包含原始论文 PDF，且不含 `output/output/` 等重复路径） |
| `uncertainty` | `array` | 异常/缺项/降级记录（无异常为 `[]`）；每条含 `item`, `status`（`"missing"`\|`"needs_review"`\|`"degraded"`）, `reason`, `impact` |
| `limits` | `array` | 局限性与未完成项说明（无局限为 `[]`） |

### `status` 严格判定条件（严禁无谓自我降级）
- `"success"`：`.pptx` 可打开且继承目标母版、可见页数 ≤ `max_slides`、真实生成非空白 `preview.pdf` + `slide-*.png` 且三方页数一致、无致命 `[ERROR]`。**注意：若仅是源论文客观未报告某指标（如未测跨域泛化）且已在页面标 `"未报告"` 并记入 `uncertainty`，成品与渲染本身完整无缺，则必须标 `"success"`，切勿自降 `"partial"`！**
- `"partial"`：仅当环境缺少渲染器、扫描件无法 OCR 提取、关键图件缺失阻塞交付，或经 2 轮修复仍存在影响交付完整性的未解决局限时标 `"partial"`，且 `uncertainty` 或 `limits` **必须非空**。
- `"failed"`：无法产出可打开的 `.pptx` 或核心契约严重缺失（`uncertainty` 或 `limits` 亦须非空）。

### `evidence_map[]` 四要素规范
每条记录对应页面的一条核心主张或图表引用，必须包含：
- `slide_index` (`int`)、`claim` (`string`)
- `subject_and_control` (`string`)：主体对象与对照组（无对照组写 `"无对照组（未报告）"`）
- `value_and_unit` (`string`)：原始数值、有效位与原单位（明确相对 `%` vs 绝对百分点）
- `condition_qualifier` (`string`)：样本量、实验条件、统计显著性或相关性/因果限定词
- `source_anchor` (`string`)：精确原文定位（如 `Section 3.2, Fig. 3, p.5`）
- `verbatim_quote` (`string`)：论文原文逐字短句锚点
- `kind` (`string`)：`"experimental_result"` \| `"schematic"` \| `"quoted_statement"` \| `"derived"`
- `figure_policy` (`string`)：`"original_cropped"` \| `"redrawn_from_table"` \| `"missing_or_unextractable"` \| `"none"`
- `verification_status` (`string`)：`"verified"` \| `"missing"` \| `"needs_review"`

---

## 四、最小合法示例（⚠️ 虚构示意，非官方正式案例结果）

```json
{
  "case_id": "demo-paper-001",
  "mode": "generate",
  "status": "success",
  "deck": {
    "title": "示例论文汇报：轻量多尺度融合网络",
    "audience": "课题组组会",
    "time_minutes": 10,
    "max_slides": 8,
    "slide_count_actual": 2,
    "main_line": "长尾漏检问题→多尺度融合模块→基准性能与延迟证据→跨域局限与结论",
    "template_used": "/input/template.pptx",
    "starting_deck_used": null,
    "slides": [
      {
        "index": 1,
        "role": "title",
        "layout": "Title Slide",
        "title": "轻量多尺度融合网络",
        "claim": "开场点明研究主题与汇报主线",
        "bullets": [],
        "figures": [],
        "notes": "开场一句话说明现有方法在长尾类别上的漏检痛点，引出本文方法。",
        "preserved": false
      },
      {
        "index": 2,
        "role": "evidence",
        "layout": "Title and Content",
        "title": "主实验性能与延迟对比",
        "claim": "方法 M 在数据集 D 上 F1 达 0.87（较基线 Z 的 0.81 高 0.06 个绝对点），延迟降至 11.5 ms。",
        "bullets": [
          "数据集 D（N=1,200）：F1 0.87 vs 基线 Z 0.81（+0.06 绝对点）",
          "推理延迟由 24.0 ms 降至 11.5 ms（单卡 A100）",
          "跨域数据集泛化结果：原文未报告"
        ],
        "figures": [{"paper_ref": "Fig. 3", "page": 5, "kind": "experimental_result"}],
        "notes": "指向 Fig. 3 强调长尾类别提升；若被问跨域泛化，说明原文仅测数据集 D。",
        "preserved": false
      }
    ]
  },
  "evidence_map": [
    {
      "slide_index": 2,
      "claim": "方法 M 在数据集 D 上 F1 达 0.87 且延迟降至 11.5 ms",
      "subject_and_control": "方法 M vs 基线 Z",
      "value_and_unit": "F1 0.87 vs 0.81 (+0.06 绝对点); 延迟 11.5 ms vs 24.0 ms",
      "condition_qualifier": "数据集 D (N=1,200), 单卡 A100; 跨域泛化未报告",
      "source_anchor": "Section 3.2, Fig. 3, p.5",
      "verbatim_quote": "Method M raises F1 from 0.81 to 0.87 on dataset D while cutting latency to 11.5 ms.",
      "kind": "experimental_result",
      "figure_policy": "original_cropped",
      "verification_status": "verified"
    }
  ],
  "rendering": {
    "pptx_path": "/app/output/slides.pptx",
    "pdf_path": "/app/output/preview/preview.pdf",
    "png_paths": ["/app/output/preview/slide-01.png", "/app/output/preview/slide-02.png"],
    "page_counts": {"pptx": 2, "pdf": 2, "png": 2},
    "font_check": {"required_fonts": ["Noto Sans CJK SC"], "missing_fonts": []},
    "renderer_cmd": "soffice --headless --convert-to pdf + pdftoppm -png -r 150",
    "checked": true
  },
  "change_records": [
    {"slide_index": 2, "action": "added", "what": "构建主实验对比页", "why": "支撑核心性能主张", "before_summary": "无", "after_summary": "补充 Fig. 3 原图与未报告跨域局限"}
  ],
  "sources": ["/input/case.json", "/input/paper.pdf", "/input/template.pptx"],
  "uncertainty": [
    {"item": "跨域泛化性能", "status": "missing", "reason": "源论文未测试跨域数据集", "impact": "第 2 页标注未报告，主交付与渲染完整仍标 success"}
  ],
  "limits": []
}
```
