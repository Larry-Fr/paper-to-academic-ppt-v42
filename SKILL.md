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

# Paper to academic slides · v4.2

Follow /input/case.json and the original paper. Match the requested language, audience, time, template and slide limit. Use /app/work for drafts and /app/output for delivery. Set TOOL to /skills/weekly-skill/scripts/paper_ppt_tool.py or the installed scripts/paper_ppt_tool.py.

## Read the paper
Run `python3 "$TOOL" inspect --input /input --work /app/work`. Use paper_text.txt and inspect_report.json to locate the main result, constraints and available layouts. Check the original PDF for equations, figures and ambiguous extraction. Use OCR for scans if available and disclose gaps.

## Decide what earns a slide
Start from the question the audience must be able to answer. For each central contribution, connect the mechanism that explains it to the experiment that tests it and the boundary of the claim. Check required questions against these links while choosing pages. No separate plan file.
When space is tight, merge background or repeated benchmarks first. Keep the strongest comparator and any ablation, negative finding or second setting that would change the conclusion. Do not select just the first table. Mention consequential omissions in the notes or uncertainty.
For example, a higher aggregate score does not imply a win on every task. Match the model size, data split and baseline in the same row. A score rising from 75.1 to 82.1 gains 7.0 score points. Use a relative percent only with a stated denominator.

## Build directly with python-pptx
Use the supplied master and layouts. Remove only sample slides and their relationships. In edit mode start from the existing deck, leave preserved slides untouched (including images, notes and visibility), and record changes using final slide indices.
Give each content slide a takeaway and its evidence. Use editable text and tables, proportional crops of original figures with readable labels, and explicit East Asian fonts for Chinese. Speaker notes should explain interpretation and transitions. Adapt density to the content.
As you write, anchor key claims to the source page and figure, table or section. Distinguish measurements, diagrams, prior work and derived values. Keep units, conditions and precision. Never invent missing results.
Save the requested PPTX (default slides.pptx) and result.json. Use the case output_contract exactly. Consult FORMAT.md for the default structure and preview paths.

## Render and finish
Run `python3 "$TOOL" audit --input /input --output /app/output --work /app/work --sync-rendering`. Default results get preview metadata automatically. Custom contracts stay untouched: use audit_report.json to fill only requested preview fields and verify the selected schema branch.
Fix blocking errors and rerun once if needed. Warnings are leads, not a checklist. Verify that the headline conclusion still holds against the source and the exported slide. Do not rerender for metadata-only edits.
Without complete renders, disclose the limitation and use partial under the default contract. An unreported metric alone does not invalidate a complete deck. Save early and stay within the case budget (64 requests / 900 seconds unless specified otherwise).
