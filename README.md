# Office — Aariz

Academic document and presentation generators for this workspace.

## Agentic AI literature review (v3)

| File | Description |
|------|-------------|
| `create_agentic_ai_slides.py` | Builds **Agentic AI Literature Review v3.pptx** (nature-skills revised deck) |
| `create_pare_ai_paper.py` | IEEE-format literature review → `pare ai.docx` |
| `output/qa_report.md` | Self-review QA log for slide deck v3 |
| `slide_figures/` | Publication-style charts used in v3 slides |

### Run v3 slides

```bash
pip install python-pptx matplotlib numpy
python create_agentic_ai_slides.py
```

Output: `Agentic AI Literature Review v3.pptx`

### Other generators

- `create_spacex_report.py` → `spacex.docx`
- `example.docx` — sample Word file

## Nature skills

Install script: `install-nature-skills.ps1` (copies nature-skills into `~/.cursor/skills/`).
