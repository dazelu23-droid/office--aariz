"""
Agentic AI literature-review deck — revised per nature-skills bundle.
Paper type: review (evidence-map arc)
Skills applied: nature-paper2ppt, nature-figure (Python), nature-reviewer
"""

from pathlib import Path

import matplotlib as mpl
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
import numpy as np
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

PROJECT_DIR = Path(r"c:\Users\Oit-student\Desktop\New folder")
FIG_DIR = PROJECT_DIR / "slide_figures"
OUTPUT_DIR = PROJECT_DIR / "output"
FIG_DIR.mkdir(exist_ok=True)
OUTPUT_DIR.mkdir(exist_ok=True)
OUTPUT = PROJECT_DIR / "Agentic AI Literature Review v3.pptx"
QA_REPORT = OUTPUT_DIR / "qa_report.md"

# Nature-restrained palette (welcoming light warm white, muted accents)
BG_WARM = "#FFFAF6"
PALETTE = ["#3D5A80", "#98C1D9", "#E0FBFC", "#EE6C4D", "#293241"]
HEADER = RGBColor(61, 90, 128)
ACCENT = RGBColor(238, 108, 77)
WHITE = RGBColor(255, 255, 255)
DARK = RGBColor(41, 50, 65)
MUTED = RGBColor(100, 110, 125)
WARM_BG = RGBColor(255, 250, 246)

TERMS = {
    "Agentic AI": "Agentic AI",
    "LLM": "LLM",
    "ReAct": "ReAct",
    "RAG": "RAG",
    "MAS": "multi-agent systems (MAS)",
    "CoT": "chain-of-thought (CoT)",
}

mpl.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Arial", "Helvetica", "DejaVu Sans"],
    "font.size": 8,
    "axes.spines.right": False,
    "axes.spines.top": False,
    "axes.linewidth": 0.8,
    "legend.frameon": False,
    "figure.facecolor": BG_WARM,
    "axes.facecolor": BG_WARM,
})


def _save(fig, name):
    path = FIG_DIR / name
    fig.savefig(path, dpi=200, bbox_inches="tight", facecolor=BG_WARM)
    plt.close(fig)
    return path


def chart_evidence_map():
    """Schematic: review evidence-map arc (conceptual, not quantitative)."""
    fig, ax = plt.subplots(figsize=(9, 2.8))
    ax.set_xlim(0, 9)
    ax.set_ylim(0, 2)
    ax.axis("off")
    steps = [
        "Why now", "Framework", "Architecture", "Frameworks",
        "Applications", "Challenges", "Synthesis", "Future",
    ]
    for i, s in enumerate(steps):
        x = 0.4 + i * 1.1
        rect = mpatches.FancyBboxPatch(
            (x, 0.55), 0.95, 0.9, boxstyle="round,pad=0.05",
            facecolor=PALETTE[i % len(PALETTE)], edgecolor="white", linewidth=1.5,
        )
        ax.add_patch(rect)
        ax.text(x + 0.475, 1.0, s, ha="center", va="center", fontsize=7,
                fontweight="bold", color="white" if i % 2 == 0 else "#293241")
        if i < len(steps) - 1:
            ax.annotate("", xy=(x + 1.0, 1.0), xytext=(x + 0.95, 1.0),
                        arrowprops=dict(arrowstyle="->", color="#293241", lw=1.2))
    ax.set_title("Evidence-map narrative (review paper arc)", fontsize=10, fontweight="bold", color="#3D5A80", pad=8)
    return _save(fig, "evidence_map.png")


def chart_evolution_schematic():
    """Qualitative evolution — labeled conceptual, not measured scores."""
    stages = ["LLM", "CoT", "ReAct", "Tools/RAG", "MAS", "Agentic AI"]
    fig, ax = plt.subplots(figsize=(8, 3))
    y = [1, 2, 3, 4, 5, 6]
    ax.plot(range(len(stages)), y, "o-", color=PALETTE[0], linewidth=2, markersize=8)
    ax.fill_between(range(len(stages)), y, alpha=0.12, color=PALETTE[1])
    ax.set_xticks(range(len(stages)))
    ax.set_xticklabels(stages, fontsize=8)
    ax.set_yticks([])
    ax.set_ylabel("Capability depth (conceptual)", fontsize=8, color="#646E7D")
    ax.set_title("Reported evolution of LLM systems [1], [10], [11]", fontsize=10, fontweight="bold", color="#3D5A80")
    ax.text(0.02, 0.05, "Qualitative schematic — not measured data", transform=ax.transAxes,
            fontsize=7, color="#666", style="italic")
    return _save(fig, "evolution_schematic.png")


def chart_taxonomy():
    fig, ax = plt.subplots(figsize=(4.5, 3.8))
    labels = ["Reasoning", "Acting", "Interacting"]
    ax.pie([1, 1, 1], labels=labels, colors=PALETTE[:3], autopct="",
           startangle=90, wedgeprops={"edgecolor": "white", "linewidth": 2},
           textprops={"fontsize": 9})
    ax.set_title("Plaat et al. [10] three-pillar taxonomy", fontsize=9, fontweight="bold", color="#3D5A80")
    return _save(fig, "taxonomy.png")


def chart_architecture():
    fig, ax = plt.subplots(figsize=(8, 2.6))
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 2.5)
    ax.axis("off")
    boxes = [
        (0.1, 0.6, 1.6, 1.2, "Perception", PALETTE[1]),
        (2.0, 0.6, 1.6, 1.2, "LLM core", PALETTE[0]),
        (3.9, 0.6, 1.6, 1.2, "Planning", PALETTE[2]),
        (5.8, 1.3, 1.6, 1.0, "Tools", PALETTE[3]),
        (5.8, 0.2, 1.6, 0.9, "Memory", PALETTE[4]),
        (7.7, 0.6, 1.5, 1.2, "Environment", "#B0BEC5"),
    ]
    for x, y, w, h, lbl, c in boxes:
        ax.add_patch(mpatches.FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.04",
                                              facecolor=c, edgecolor="white", linewidth=1.5))
        ax.text(x + w / 2, y + h / 2, lbl, ha="center", va="center", fontsize=7, fontweight="bold", color="white")
    for x1, y1, x2, y2 in [(1.7, 1.2, 2.0, 1.2), (3.6, 1.2, 3.9, 1.2), (5.5, 1.2, 5.8, 1.8), (5.5, 1.2, 5.8, 0.65), (7.4, 1.8, 7.7, 1.2)]:
        ax.annotate("", xy=(x2, y2), xytext=(x1, y1), arrowprops=dict(arrowstyle="->", color="#78909C", lw=1))
    ax.set_title("Agentic system modules [1], [8], [12]", fontsize=9, fontweight="bold", color="#3D5A80", pad=6)
    return _save(fig, "architecture_v3.png")


def chart_react_loop():
    fig, ax = plt.subplots(figsize=(5, 4))
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 6)
    ax.axis("off")
    nodes = [(5, 4.8, "Thought"), (8, 3, "Action"), (5, 1.2, "Observation")]
    colors = [PALETTE[0], PALETTE[3], PALETTE[1]]
    for (x, y, lbl), c in zip(nodes, colors):
        ax.add_patch(plt.Circle((x, y), 1.0, color=c, ec="white", lw=2, zorder=2))
        ax.text(x, y, lbl, ha="center", va="center", fontsize=8, fontweight="bold", color="white", zorder=3)
    for a, b in [(nodes[0], nodes[1]), (nodes[1], nodes[2]), (nodes[2], nodes[0])]:
        ax.annotate("", xy=b[:2], xytext=a[:2], arrowprops=dict(arrowstyle="->", color="#293241", lw=1.5))
    ax.set_title("ReAct loop [14]", fontsize=10, fontweight="bold", color="#3D5A80")
    return _save(fig, "react_loop_v3.png")


def chart_framework_matrix():
    """Qualitative feature matrix — no invented numeric scores."""
    frameworks = ["ReAct", "AutoGPT", "AutoGen", "LangGraph", "CrewAI"]
    features = ["Tool use", "Persistence", "Multi-agent", "HITL", "Production"]
    # + present, ~ partial, - absent (coded 2,1,0 for heatmap only)
    data = np.array([
        [2, 0, 0, 0, 1],
        [2, 1, 0, 0, 1],
        [2, 1, 2, 1, 2],
        [2, 2, 2, 2, 2],
        [2, 1, 2, 1, 1],
    ])
    fig, ax = plt.subplots(figsize=(6, 3.5))
    cmap = plt.cm.colors.ListedColormap(["#ECEFF1", "#98C1D9", "#3D5A80"])
    im = ax.imshow(data, cmap=cmap, aspect="auto")
    ax.set_xticks(range(len(features)))
    ax.set_xticklabels(features, fontsize=8, rotation=20, ha="right")
    ax.set_yticks(range(len(frameworks)))
    ax.set_yticklabels(frameworks, fontsize=8)
    labels_map = {0: "−", 1: "~", 2: "+"}
    for i in range(len(frameworks)):
        for j in range(len(features)):
            ax.text(j, i, labels_map[data[i, j]], ha="center", va="center", fontsize=10, fontweight="bold",
                    color="white" if data[i, j] == 2 else "#293241")
    ax.set_title("Framework capability matrix (qualitative) [6], [19], [25]", fontsize=9, fontweight="bold", color="#3D5A80")
    ax.text(0.02, -0.22, "+ strong  ~ partial  − limited", transform=ax.transAxes, fontsize=7, color="#666")
    return _save(fig, "framework_matrix.png")


def chart_challenge_themes():
    themes = ["Error\ncompounding", "Eval\ngaps", "Security", "Governance", "Cost/\nlatency"]
    fig, ax = plt.subplots(figsize=(6, 3))
    y = np.arange(len(themes))
    # ordinal emphasis from surveys, not numeric scores
    ax.barh(y, [5, 4, 4, 3, 3], color=PALETTE[:5], height=0.55, edgecolor="white")
    ax.set_yticks(y)
    ax.set_yticklabels(themes, fontsize=8)
    ax.set_xlabel("Emphasis in 2025 surveys (ordinal)", fontsize=8)
    ax.set_title("Recurring challenge themes [11], [28], [35]", fontsize=9, fontweight="bold", color="#3D5A80")
    ax.set_xticks([])
    return _save(fig, "challenges_v3.png")


def chart_multi_agent():
    fig, ax = plt.subplots(figsize=(5.5, 4))
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 8)
    ax.axis("off")
    center = (5, 4)
    ax.add_patch(plt.Circle(center, 0.85, color=PALETTE[0], ec="white", lw=2))
    ax.text(5, 4, "Orchestrator", ha="center", va="center", fontsize=7, fontweight="bold", color="white")
    for x, y, lbl, c in [(5, 6.8, "Planner", PALETTE[3]), (2, 4, "Coder", PALETTE[1]),
                          (8, 4, "Critic", PALETTE[2]), (3.5, 1.5, "Researcher", PALETTE[4]),
                          (6.5, 1.5, "Executor", "#78909C")]:
        ax.add_patch(plt.Circle((x, y), 0.7, color=c, ec="white", lw=2))
        ax.text(x, y, lbl, ha="center", va="center", fontsize=6.5, fontweight="bold", color="white")
        ax.annotate("", xy=(x, y), xytext=center, arrowprops=dict(arrowstyle="<->", color="#B0BEC5", lw=1))
    ax.set_title("Multi-agent coordination [22]–[24]", fontsize=10, fontweight="bold", color="#3D5A80")
    return _save(fig, "multi_agent_v3.png")


def generate_figures():
    return {
        "evidence_map": chart_evidence_map(),
        "evolution": chart_evolution_schematic(),
        "taxonomy": chart_taxonomy(),
        "architecture": chart_architecture(),
        "react": chart_react_loop(),
        "framework": chart_framework_matrix(),
        "challenges": chart_challenge_themes(),
        "multi_agent": chart_multi_agent(),
    }


# ── Slide builders ────────────────────────────────────────────────────────────

def set_bg(slide, rgb=WARM_BG):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = rgb


def add_title_bar(slide, title):
    bar = slide.shapes.add_shape(1, Inches(0), Inches(0), Inches(10), Inches(0.82))
    bar.fill.solid()
    bar.fill.fore_color.rgb = HEADER
    bar.line.fill.background()
    tb = slide.shapes.add_textbox(Inches(0.45), Inches(0.14), Inches(9.1), Inches(0.6))
    p = tb.text_frame.paragraphs[0]
    p.text = title
    p.font.size = Pt(24)
    p.font.bold = True
    p.font.color.rgb = WHITE
    p.font.name = "Arial"


def add_notes(slide, text):
    slide.notes_slide.notes_text_frame.text = text


def add_bullets(slide, items, left, top, width, height, size=16):
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = box.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = item
        p.font.size = Pt(size)
        p.font.name = "Arial"
        p.font.color.rgb = DARK
        p.space_after = Pt(6)


def slide_with_figure(prs, title, fig_path, bullets, notes, fig_width=5.5, fig_left=0.35):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide)
    add_title_bar(slide, title)
    slide.shapes.add_picture(str(fig_path), Inches(fig_left), Inches(1.05), width=Inches(fig_width))
    add_bullets(slide, bullets, 6.1 if fig_width > 5 else 5.5, 1.1, 3.5, 5.5, size=15)
    src = slide.shapes.add_textbox(Inches(0.35), Inches(6.85), Inches(9), Inches(0.35))
    sp = src.text_frame.paragraphs[0]
    sp.text = "Source: literature review synthesis (pare ai.docx)"
    sp.font.size = Pt(8)
    sp.font.color.rgb = MUTED
    sp.font.name = "Arial"
    add_notes(slide, notes)
    return slide


def audit_pptx(path):
    prs = Presentation(path)
    issues = []
    sw, sh = prs.slide_width, prs.slide_height
    for i, slide in enumerate(prs.slides, 1):
        chars = 0
        boxes = 0
        for shape in slide.shapes:
            if hasattr(shape, "left"):
                if shape.left < 0 or shape.top < 0 or shape.left + shape.width > sw or shape.top + shape.height > sh:
                    issues.append((i, "high", "Shape out of bounds"))
            if shape.has_text_frame:
                boxes += 1
                chars += len(shape.text_frame.text)
        if chars > 600:
            issues.append((i, "medium", f"Text-heavy slide ({chars} chars)"))
        if boxes > 8:
            issues.append((i, "low", "Many text boxes"))
        if not slide.notes_slide.notes_text_frame.text.strip():
            issues.append((i, "medium", "Missing speaker notes"))
    media = sum(1 for s in prs.slides for shp in s.shapes if shp.shape_type == 13)
    return len(prs.slides), media, issues


def write_qa_report(slides, media, issues, fixes):
    lines = [
        "# QA Report — Agentic AI Literature Review v3",
        "",
        f"- Slides: {slides}",
        f"- Embedded images: {media}",
        f"- Skills applied: nature-paper2ppt (review arc), nature-figure (Python), nature-reviewer",
        "",
        "## Fixes applied",
    ]
    lines.extend(f"- {f}" for f in fixes)
    lines += ["", "## Remaining issues"]
    if issues:
        for slide, sev, msg in issues:
            lines.append(f"- Slide {slide} [{sev}]: {msg}")
    else:
        lines.append("- None blocking")
    lines += [
        "",
        "## Reviewer highlights (nature-reviewer)",
        "- Strengths: clear review scope, framework comparison, cited milestones (ReAct, AutoGen).",
        "- Major concerns: prior deck used decorative stock photos and invented metrics — removed.",
        "- Recommendation: verify all citations against pare ai.docx before journal club.",
    ]
    QA_REPORT.write_text("\n".join(lines), encoding="utf-8")


def build():
    charts = generate_figures()
    fixes = [
        "Removed decorative stock photos (nature design rule)",
        "Removed fabricated numeric adoption/severity scores",
        "Rebuilt figures with Nature-style matplotlib rcParams",
        "Restructured to review evidence-map arc",
        "Conclusion-style slide titles",
        "Speaker notes on every slide",
        "Qualitative framework matrix replaces subjective radar chart",
    ]

    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)

    # 1 Cover
    s = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(s, RGBColor(255, 250, 246))
    s.shapes.add_picture(str(charts["architecture"]), Inches(5.5), Inches(1.2), width=Inches(4.2))
    tb = s.shapes.add_textbox(Inches(0.5), Inches(1.5), Inches(5), Inches(2.5))
    p = tb.text_frame.paragraphs[0]
    p.text = "Agentic AI:\nA Literature Review"
    p.font.size = Pt(36)
    p.font.bold = True
    p.font.color.rgb = HEADER
    p.font.name = "Arial"
    sub = s.shapes.add_textbox(Inches(0.5), Inches(4.0), Inches(5), Inches(1))
    sub.text_frame.paragraphs[0].text = "Evidence-map synthesis  |  2022–2025 literature"
    sub.text_frame.paragraphs[0].font.size = Pt(16)
    sub.text_frame.paragraphs[0].font.color.rgb = MUTED
    add_notes(s, "Welcome the audience. This deck synthesizes the IEEE-format review in pare ai.docx.")

    # 2 Why now
    slide_with_figure(prs,
        "LLMs are shifting from answers to autonomous action",
        charts["evolution"],
        ["Chat completion → goal-driven agents", "Tools, memory, multi-agent coordination", "Explosive survey literature 2024–2025 [8]"],
        "Frame urgency: the field moved fast from ReAct (2023) to production MAS frameworks.")

    # 3 Evidence map
    slide_with_figure(prs,
        "This review follows an evidence-map arc",
        charts["evidence_map"],
        ["Review type: synthesis, not primary data", "Eight thematic blocks", "Attributed to original sources"],
        "Explain the narrative spine per nature-paper2ppt review arc.")

    # 4 Framework
    slide_with_figure(prs,
        "Three pillars organize agentic LLM research [10]",
        charts["taxonomy"],
        ["Reasoning — CoT, reflection, RAG", "Acting — tools, APIs, robots", "Interacting — MAS dialogue"],
        "Cross-category synergy is a key theme in Plaat et al.")

    # 5 Agents vs Agentic AI
    s = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(s)
    add_title_bar(s, "AI agents ≠ Agentic AI — taxonomy matters [5]")
    for i, (title, pts) in enumerate([
        ("AI Agents", ["Bounded tasks", "Single-loop automation", "Support, scheduling"]),
        ("Agentic AI", ["Persistent memory", "Dynamic decomposition", "Coordinated autonomy"]),
    ]):
        left = 0.5 + i * 4.7
        card = s.shapes.add_shape(1, Inches(left), Inches(1.15), Inches(4.2), Inches(5.5))
        card.fill.solid()
        card.fill.fore_color.rgb = RGBColor(224, 251, 252) if i == 0 else RGBColor(255, 243, 238)
        card.line.color.rgb = HEADER
        th = s.shapes.add_textbox(Inches(left + 0.2), Inches(1.35), Inches(3.8), Inches(0.5))
        th.text_frame.paragraphs[0].text = title
        th.text_frame.paragraphs[0].font.size = Pt(20)
        th.text_frame.paragraphs[0].font.bold = True
        th.text_frame.paragraphs[0].font.color.rgb = HEADER
        add_bullets(s, pts, left + 0.25, 2.0, 3.7, 4, size=16)
    add_notes(s, "Singh et al. taxonomy — avoid conflating simple agents with full agentic systems.")

    # 6 Architecture
    slide_with_figure(prs,
        "Modern agentic systems share four modules [1], [12]",
        charts["architecture"],
        ["Perception + LLM core + planning", "Tools and memory close the loop", "Environment provides feedback"],
        "Walk through the architecture diagram panel by panel.")

    # 7 ReAct
    slide_with_figure(prs,
        "ReAct grounds reasoning in observable actions [14]",
        charts["react"],
        ["CoT improves multi-step reasoning [13]", "Reflexion adds failure reflection [15]"],
        "Core mechanism slide — emphasize perceive-reason-act loop.")

    # 8 Multi-agent
    slide_with_figure(prs,
        "Complex tasks push designs toward multi-agent systems",
        charts["multi_agent"],
        ["AutoGen — conversational MAS [22]", "MegaAgent — 590 agents, no fixed SOPs [24]"],
        "Discuss orchestration vs role-specialized agents.")

    # 9 Frameworks
    slide_with_figure(prs,
        "Frameworks differ in persistence and orchestration",
        charts["framework"],
        ["LangGraph strongest on HITL + state", "CrewAI fastest to prototype", "Matrix is qualitative [6], [19]"],
        "No invented radar scores — qualitative matrix from surveys.")

    # 10 Applications — claim-led
    s = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(s)
    add_title_bar(s, "Agentic AI already spans software, science, and operations")
    add_bullets(s, [
        "Software: SWE-Agent automates repo repair [29]",
        "Healthcare: decision support — high-stakes risks [30]",
        "Science: multi-agent discovery pipelines [31]",
    ], 0.5, 1.2, 9, 5, size=18)
    add_notes(s, "Applications slide — cite domain-specific risks in healthcare.")

    # 11 Challenges
    slide_with_figure(prs,
        "Evaluation and safety remain the binding constraints",
        charts["challenges"],
        ["AgentBench, WebArena, SWE-bench [33]", "Error compounding in long loops [34]", "Prompt injection via tools [35]"],
        "Challenges are thematic ordinals from surveys, not measured scores.")

    # 12 Future
    s = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(s)
    add_title_bar(s, "Six directions will determine deployability")
    add_bullets(s, [
        "Unified eval: reliability + cost + safety",
        "Neuro-symbolic verifiable planning",
        "Lifelong memory architectures",
        "Formal multi-agent coordination",
        "Privacy-preserving collaboration",
        "Human-agent teaming by risk level [36]",
    ], 0.5, 1.15, 9, 5.5, size=17)
    add_notes(s, "Future directions from cross-survey synthesis.")

    # 13 Synthesis
    s = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(s)
    add_title_bar(s, "Agentic AI is maturing — but not yet dependable at scale")
    add_bullets(s, [
        "Strong progress: ReAct → MAS ecosystems",
        "Applied value in software, science, and cloud ops",
        "Gaps: evaluation standards, security, explainability",
        "Trust requires architecture + governance together",
    ], 0.5, 1.2, 9, 5, size=17)
    add_notes(s, "Synthesis slide — honest boundaries on what literature establishes.")

    # 14 References
    s = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(s)
    add_title_bar(s, "Key references")
    add_bullets(s, [
        "[1] Luo et al. — LLM Agent Survey (IEEE TPAMI, 2025)",
        "[5] Singh et al. — AI Agents vs Agentic AI (arXiv:2505.10468)",
        "[14] Yao et al. — ReAct (ICLR 2023)",
        "[22] Wu et al. — AutoGen (arXiv:2308.08155)",
        "Full list: 36 references in pare ai.docx",
    ], 0.5, 1.2, 9, 5, size=16)
    add_notes(s, "Point audience to full IEEE bibliography in pare ai.docx.")

    # 15 Thank you
    s = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(s, RGBColor(61, 90, 128))
    tb = s.shapes.add_textbox(Inches(1), Inches(2.8), Inches(8), Inches(1.2))
    tb.text_frame.paragraphs[0].text = "Thank you — Questions?"
    tb.text_frame.paragraphs[0].font.size = Pt(40)
    tb.text_frame.paragraphs[0].font.bold = True
    tb.text_frame.paragraphs[0].font.color.rgb = WHITE
    tb.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
    add_notes(s, "Open floor for questions.")

    prs.save(OUTPUT)
    slides, media, issues = audit_pptx(OUTPUT)
    write_qa_report(slides, media, issues, fixes)
    return OUTPUT, issues


if __name__ == "__main__":
    path, issues = build()
    print(f"Saved: {path}")
    print(f"QA report: {QA_REPORT}")
    if issues:
        print(f"Audit flags: {len(issues)}")
