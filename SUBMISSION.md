# Paper to academic slides · v4.2

## 好任务 · Research talks under a page limit
A short talk must explain what changed, which comparison supports it and where it stops holding. The Skill supports generation from a paper and edits to an existing deck with protected slides.

## 好作品 · How to use
Example: “Turn /input/paper.pdf into an eight-slide group talk using /input/template.pptx. Explain the key mechanism and strongest counterexample. Include notes and previews.”
Use Python 3 and python-pptx for authoring. The inspection and audit script uses the standard library, with pdftotext or pypdf for extraction, Pillow for image work and LibreOffice plus Poppler for previews. See SKILL.md for both commands and FORMAT.md for default output. The agent chooses the narrative and verifies scientific meaning. The tool cannot certify claims or detect every image substitution.

## 好效果 · Evidence and limits
An earlier five-paper comparison exposed omitted mechanisms and secondary experiments. This revision removes uniform bullet and note quotas, prioritizes evidence that changes conclusions, and keeps custom result files untouched. Local synthetic regression cases check file selection, optional and alternative fields, preview metadata and false success. They do not establish an improvement over an unaided agent. That requires matched paper, model, template, budget and blind review.
