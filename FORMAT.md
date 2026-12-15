# Delivery reference · v4.2

The case contract takes precedence (100% 优先). Do not copy schema keywords into result.json. The tool lists unconditional fields, not a full schema verdict. Check alternatives, nested requirements and forbidden keys against the case. With a custom contract, audit never writes result.json.

Deliver under /app/output:
- slides.pptx or the exact output_pptx / output_filename requested.
- preview/preview.pdf and preview/slide-01.png onward, exported with LibreOffice and pdftoppm. Resolve names from audit_report.json under preview/. Compare visible slide counts, check for clipping and confirm readable evidence. If fc-list is unavailable, font availability is unknown.
- result.json with real input paths, final slide numbers and actual rendering metadata. Under default sync the renderer fills rendering. Set status yourself after checking the files.

## Default fields

Use the example below for field names. Use generate or edit. Map each material claim to its subject and control, value and unit, conditions and precise source. Include a short direct quote. Use experimental_result, schematic, quoted_statement or derived. For a missing figure use missing_or_unextractable with needs_review. Record preserved, modified, added or removed slides in change_records.
Use success for a usable deck with complete matching previews. For a blocking limitation use partial, or failed if no usable deck can be delivered. Explain either in uncertainty or limits. When rendering is unavailable use null PDF, empty PNG list and checked=false. Distinguish missing source evidence from a processing failure.

## Fictional one-slide example, never reuse as data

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
    "slide_count_actual": 1,
    "main_line": "比较方法 M 和基线 Z 的 F1 与延迟，说明跨域证据的局限。",
    "template_used": "/input/template.pptx",
    "starting_deck_used": null,
    "slides": [
      {
        "index": 1,
        "role": "evidence",
        "layout": "Title and Content",
        "title": "主实验性能与延迟对比",
        "claim": "方法 M 在数据集 D 上 F1 达 0.87（较基线 Z 的 0.81 高 0.06 个绝对点），延迟降至 11.5 ms。",
        "bullets": [
          "数据集 D（N=1,200）：F1 0.87 vs 基线 Z 0.81（+0.06 绝对点）",
          "推理延迟由 24.0 ms 降至 11.5 ms（单卡 A100）",
          "跨域数据集泛化结果：原文未报告"
        ],
        "figures": [
          {
            "paper_ref": "Fig. 3",
            "page": 5,
            "kind": "experimental_result"
          }
        ],
        "notes": "两项指标均来自数据集 D。请注意，单卡延迟不能直接外推到其他硬件，本文也未测试跨域泛化。",
        "preserved": false
      }
    ]
  },
  "evidence_map": [
    {
      "slide_index": 1,
      "claim": "方法 M 在数据集 D 上 F1 达 0.87 且延迟降至 11.5 ms",
      "subject_and_control": "方法 M vs 基线 Z",
      "value_and_unit": "F1 0.87 vs 0.81 (+0.06 绝对点); 延迟 11.5 ms vs 24.0 ms",
      "condition_qualifier": "数据集 D (N=1,200), 单卡 A100; 跨域泛化未报告",
      "source_anchor": "Section 3.2, Fig. 3, p.5",
      "verbatim_quote": "On D (N=1,200), M vs Z achieved F1 of 0.87 vs 0.81 and latency of 11.5 vs 24.0 ms on one A100.",
      "kind": "experimental_result",
      "figure_policy": "original_cropped",
      "verification_status": "verified"
    }
  ],
  "rendering": {
    "pptx_path": "/app/output/slides.pptx",
    "pdf_path": "/app/output/preview/preview.pdf",
    "png_paths": [
      "/app/output/preview/slide-01.png"
    ],
    "page_counts": {
      "pptx": 1,
      "pdf": 1,
      "png": 1
    },
    "font_check": {
      "required_fonts": [
        "Noto Sans CJK SC"
      ],
      "missing_fonts": []
    },
    "renderer_cmd": "soffice --headless --convert-to pdf + pdftoppm -png -r 150",
    "checked": true
  },
  "change_records": [
    {
      "slide_index": 1,
      "action": "added",
      "what": "用图 3 对比 F1 和延迟",
      "why": "支撑核心性能主张",
      "before_summary": "无",
      "after_summary": "补充 Fig. 3 原图与未报告跨域局限"
    }
  ],
  "sources": [
    "/input/case.json",
    "/input/paper.pdf",
    "/input/template.pptx"
  ],
  "uncertainty": [
    {
      "item": "跨域泛化性能",
      "status": "missing",
      "reason": "源论文未测试跨域数据集",
      "impact": "第 1 页说明无法判断跨域表现。"
    }
  ],
  "limits": []
}
```
