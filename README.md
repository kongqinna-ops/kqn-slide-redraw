# KQN Slide Redraw

A local Codex skill that rebuilds image-based PowerPoint decks, slide PDFs, and screenshots from NotebookLM and similar tools as editable PowerPoint files. It recreates titles, body text, chart labels, and source notes as native PowerPoint text boxes while preserving the original layout and illustrations. It also preserves existing PowerPoint objects on slides that already contain them.

## Install and use

**[Download the Skill ZIP (v0.1.0)](https://github.com/kongqinna-ops/kqn-slide-redraw/releases/download/v0.1.0/kqn-slide-redraw-v0.1.0.zip)**

Extract the ZIP into your personal Codex skills directory. It creates a `kqn-slide-redraw` folder.

Clone or download this repository into your personal Codex skills directory as `~/.codex/skills/kqn-slide-redraw`. Make sure `SKILL.md` is at the root of that folder. Attach your source file in Codex and enter the following prompt.

> Use $kqn-slide-redraw to rebuild this deck as an editable PowerPoint.

The local scripts use Python, Pillow, and python-pptx. PDF extraction requires PyMuPDF. Background repair requires OpenCV and NumPy.

- [Skill instructions (Chinese)](SKILL.md)
- [Script commands and slide layout format (Chinese)](references/workflow.md)

Complex illustrations and chart bars can remain part of the background image. If you need the bars to update when you change the values, ask Codex to rebuild the chart as a native PowerPoint chart.
