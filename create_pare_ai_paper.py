"""Generate IEEE conference-format literature review on Agentic AI -> pare ai.docx."""

from pathlib import Path

import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

PROJECT_DIR = Path(r"c:\Users\Oit-student\Desktop\New folder")
FIG_DIR = PROJECT_DIR / "paper_figures"
FIG_DIR.mkdir(exist_ok=True)
OUTPUT = PROJECT_DIR / "pare ai.docx"

FONT = "Times New Roman"
BODY_SIZE = 10
REF_SIZE = 8
TITLE_SIZE = 24
AUTHOR_SIZE = 11


def set_run_font(run, name=FONT, size=BODY_SIZE, bold=False, italic=False, color=None):
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), name)
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    if color:
        run.font.color.rgb = color


def set_section_columns(section, num_cols=2, space_inches=0.25):
    """Configure column layout on a document section (IEEE: 2 cols, 0.25 in gap)."""
    sect_pr = section._sectPr
    existing = sect_pr.find(qn("w:cols"))
    if existing is not None:
        sect_pr.remove(existing)
    cols = OxmlElement("w:cols")
    cols.set(qn("w:num"), str(num_cols))
    cols.set(qn("w:space"), str(int(space_inches * 1440)))  # twips
    sect_pr.append(cols)


def configure_page(section, two_column=False):
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.top_margin = Inches(0.75)
    section.bottom_margin = Inches(1.0)
    section.left_margin = Inches(0.625)
    section.right_margin = Inches(0.625)
    if two_column:
        set_section_columns(section, num_cols=2, space_inches=0.25)


def add_section_heading(doc, text):
    """IEEE Heading 1: centered, ALL CAPS, bold, 10 pt."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(text.upper())
    set_run_font(run, bold=True, size=BODY_SIZE)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    return p


def add_subsection_heading(doc, text):
    """IEEE Heading 2: flush left, italic, 10 pt."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = p.add_run(text)
    set_run_font(run, italic=True, size=BODY_SIZE)
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    return p


def add_body(doc, text):
    """IEEE body: justified, 10 pt, no first-line indent."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    run = p.add_run(text)
    set_run_font(run, size=BODY_SIZE)
    fmt = p.paragraph_format
    fmt.line_spacing = 1.0
    fmt.space_before = Pt(0)
    fmt.space_after = Pt(0)
    fmt.first_line_indent = Pt(0)
    return p


def add_table_caption(doc, label, description):
    """IEEE table caption: above table, centered, bold label."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r1 = p.add_run(f"{label}\n")
    set_run_font(r1, size=BODY_SIZE, bold=True)
    r2 = p.add_run(description.upper())
    set_run_font(r2, size=BODY_SIZE, bold=True)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(3)
    return p


def add_figure_caption(doc, number, description):
    """IEEE figure caption: below figure, 10 pt."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(f"Fig. {number}.  {description}")
    set_run_font(run, size=BODY_SIZE)
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(6)
    return p


def style_table_cell(cell, text, bold=False, size=BODY_SIZE):
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(text)
    set_run_font(run, size=size, bold=bold)


def create_architecture_figure() -> Path:
    """Fig. 1 — conceptual agentic AI architecture (IEEE-style diagram)."""
    fig, ax = plt.subplots(figsize=(6.5, 2.8))
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 4)
    ax.axis("off")

    boxes = [
        (0.3, 1.5, 1.8, 1.2, "Perception\n& Context", "#D6EAF8"),
        (2.5, 1.5, 1.8, 1.2, "Cognitive\nCore (LLM)", "#AED6F1"),
        (4.7, 1.5, 1.8, 1.2, "Planning &\nReasoning", "#85C1E9"),
        (6.9, 2.2, 1.8, 1.0, "Tool / API\nAction Layer", "#FADBD8"),
        (6.9, 0.5, 1.8, 1.0, "Memory\nSubsystem", "#D5F5E3"),
        (8.9, 1.5, 0.9, 1.2, "Env.", "#F9E79F"),
    ]
    for x, y, w, h, label, color in boxes:
        rect = mpatches.FancyBboxPatch(
            (x, y), w, h, boxstyle="round,pad=0.05,rounding_size=0.1",
            linewidth=1.2, edgecolor="#2C3E50", facecolor=color,
        )
        ax.add_patch(rect)
        ax.text(x + w / 2, y + h / 2, label, ha="center", va="center",
                fontsize=8, fontfamily="serif", fontweight="bold")

    arrows = [(2.1, 2.1, 2.5, 2.1), (4.3, 2.1, 4.7, 2.1), (6.5, 2.1, 6.9, 2.7),
              (6.5, 2.1, 6.9, 1.0), (8.7, 2.7, 8.9, 2.1), (8.7, 1.0, 8.9, 2.1)]
    for x1, y1, x2, y2 in arrows:
        ax.annotate("", xy=(x2, y2), xytext=(x1, y1),
                    arrowprops=dict(arrowstyle="->", color="#2C3E50", lw=1.2))

    ax.set_title("Conceptual Architecture of an Agentic AI System",
                 fontsize=10, fontfamily="serif", fontweight="bold", pad=8)
    path = FIG_DIR / "agentic_architecture.png"
    fig.savefig(path, dpi=200, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return path


def build_document():
    fig_path = create_architecture_figure()

    doc = Document()

    # --- Section 1: single-column title block (IEEE US Letter) ---
    sec1 = doc.sections[0]
    configure_page(sec1, two_column=False)

    # Title (24 pt, centered)
    title_p = doc.add_paragraph()
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_run = title_p.add_run(
        "A Literature Review of Agentic Artificial\n"
        "Intelligence: Architectures, Frameworks,\n"
        "Applications, and Open Challenges"
    )
    set_run_font(title_run, size=TITLE_SIZE)
    title_p.paragraph_format.space_after = Pt(12)

    # Authors with superscript affiliation markers (IEEE style)
    author_p = doc.add_paragraph()
    author_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    a1 = author_p.add_run("Author Name")
    set_run_font(a1, size=AUTHOR_SIZE)
    sup = author_p.add_run("1")
    set_run_font(sup, size=AUTHOR_SIZE)
    sup.font.superscript = True
    author_p.paragraph_format.space_after = Pt(12)

    # Affiliation block (9 pt, centered)
    aff_p = doc.add_paragraph()
    aff_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    aff_r = aff_p.add_run(
        "1Department of Computer Science, University Name, City, Country\n"
        "email@university.edu"
    )
    set_run_font(aff_r, size=9)
    aff_p.paragraph_format.space_after = Pt(12)

    # Abstract (italic, bold label)
    abs_p = doc.add_paragraph()
    abs_p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    abs_label = abs_p.add_run("Abstract—")
    set_run_font(abs_label, bold=True, italic=True)
    abs_text = abs_p.add_run(
        "Agentic artificial intelligence (Agentic AI) denotes a paradigm shift from "
        "passive large language model (LLM) inference toward autonomous systems that "
        "perceive goals, reason over context, invoke external tools, maintain memory, "
        "and coordinate with humans or other agents. This literature review synthesizes "
        "foundational and recent scholarship published between 2022 and 2025, spanning "
        "single-agent reasoning-action loops, tool-augmented architectures, multi-agent "
        "orchestration frameworks, and domain deployments in software engineering, "
        "healthcare, and scientific discovery. We organize the literature along four axes: "
        "(i) conceptual evolution from reactive LLMs to agentic systems; (ii) architectural "
        "components including planning, memory, and tool use; (iii) representative frameworks "
        "such as ReAct, AutoGen, LangGraph, and CrewAI; and (iv) evaluation, safety, and "
        "governance challenges including hallucination propagation, error compounding, and "
        "accountability gaps. The review concludes with research directions toward robust, "
        "scalable, and explainable agentic systems suitable for real-world deployment."
    )
    set_run_font(abs_text, italic=True)

    # Index Terms
    kw_p = doc.add_paragraph()
    kw_p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    kw_label = kw_p.add_run("Index Terms—")
    set_run_font(kw_label, bold=True, italic=True)
    kw_text = kw_p.add_run(
        "Agentic AI, large language models, autonomous agents, multi-agent systems, "
        "ReAct, tool use, retrieval-augmented generation, AI safety, literature review."
    )
    set_run_font(kw_text, italic=True)
    kw_p.paragraph_format.space_after = Pt(6)

    # --- Section 2: two-column body (IEEE continuous section break) ---
    sec2 = doc.add_section(WD_SECTION.CONTINUOUS)
    configure_page(sec2, two_column=True)

    # I. INTRODUCTION
    add_section_heading(doc, "I. INTRODUCTION")
    add_body(
        doc,
        "The rapid maturation of large language models (LLMs) has catalyzed a transition "
        "from knowledge-centric chat interfaces to action-oriented autonomous systems. "
        "Whereas early generative AI applications emphasized single-turn text completion, "
        "contemporary research pursues agents that decompose complex objectives, select "
        "tools dynamically, adapt through environmental feedback, and collaborate in "
        "multi-agent ensembles [1]–[4]. This evolution is widely termed agentic AI—a "
        "designation that, as recent taxonomic work emphasizes, must be distinguished "
        "carefully from narrower notions of task-specific AI agents [5].",
    )
    add_body(
        doc,
        "Agentic AI inherits intellectual lineages from classical intelligent agents in "
        "symbolic AI—belief-desire-intention (BDI) architectures, planning under uncertainty, "
        "and multi-agent coordination—while substituting neural generative models for "
        "handcrafted knowledge bases [6], [7]. The resulting hybrid paradigm couples the "
        "flexibility and linguistic competence of LLMs with modular tool APIs, vector "
        "retrieval, and structured orchestration graphs. Surveys published in 2024–2025 "
        "report explosive growth in peer-reviewed publications on LLM-based agents, with "
        "the majority appearing in top-tier venues including NeurIPS, ACL, and IEEE-affiliated "
        "transactions [8], [9].",
    )
    add_body(
        doc,
        "This paper presents a structured literature review of agentic AI. Our objectives "
        "are threefold: to trace the conceptual and technical evolution from reasoning-action "
        "loops to large-scale multi-agent systems; to compare dominant architectural patterns "
        "and open-source frameworks; and to synthesize recurring challenges in evaluation, "
        "reliability, and governance. The review is scoped to English-language publications "
        "from 2022 onward, prioritizing survey articles, seminal method papers, and "
        "high-impact framework descriptions.",
    )

    # II. CONCEPTUAL FOUNDATIONS
    add_section_heading(doc, "II. CONCEPTUAL FOUNDATIONS AND TERMINOLOGY")
    add_body(
        doc,
        "A growing body of literature argues that imprecise terminology impedes cumulative "
        "progress in the field. Luo et al. [1] define LLM agents as systems exhibiting "
        "goal-driven behavior and dynamic environmental adaptation, organized around "
        "methodological axes of construction, collaboration, and evolution. Complementarily, "
        "recent taxonomic work distinguishes AI agents—modular, LLM-driven automata for "
        "bounded tasks—from agentic AI systems characterized by persistent memory, dynamic "
        "task decomposition, multi-agent collaboration, and coordinated autonomy [5].",
    )
    add_body(
        doc,
        "Plaat et al. [10] organize agentic LLM research into three interdependent "
        "categories: reasoning (including reflection and retrieval), acting (tools, robots, "
        "and environment interfaces), and interacting (multi-agent communication and social "
        "simulation). Cross-category synergy is a recurring theme: retrieval augments tool "
        "selection, reflection improves multi-agent coordination, and structured reasoning "
        "benefits all agent classes [10].",
    )
    add_body(
        doc,
        "Historically, agentic capability has been framed as an evolutionary ladder: "
        "LLMs as predictors, then as reasoners via chain-of-thought prompting, and "
        "finally as autonomous agents capable of closed-loop operation [11]. Springer "
        "Nature surveys further situate the current agentic era (2022–present) as the "
        "neural counterpart to earlier symbolic deliberation, wherein agency emerges from "
        "stochastic orchestration of generative models rather than explicit logical inference [6].",
    )

    # III. ARCHITECTURAL COMPONENTS
    add_section_heading(doc, "III. ARCHITECTURAL COMPONENTS OF AGENTIC SYSTEMS")
    add_body(
        doc,
        "Across surveys, a convergent architectural decomposition emerges. Modern agentic "
        "systems typically integrate four modules: a perception and context layer (prompt "
        "assembly, retrieval, multimodal inputs), a cognitive core (the LLM performing "
        "reasoning and planning), an action layer (tool invocation, code execution, API "
        "calls), and a memory subsystem (short-term working context and long-term episodic "
        "or semantic stores) [1], [8], [12]. Fig. 1 illustrates this decomposition.",
    )

    # Figure spanning conceptual width (centered in column flow)
    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.add_run().add_picture(str(fig_path), width=Inches(3.2))
    add_figure_caption(
        doc, 1,
        "Conceptual architecture of an agentic AI system showing perception, reasoning, "
        "action, memory, and environment interaction modules.",
    )

    add_subsection_heading(doc, "A. Reasoning and Planning")
    add_body(
        doc,
        "Chain-of-thought (CoT) prompting established that explicit intermediate reasoning "
        "improves LLM performance on multi-step tasks [13]. ReAct (Reasoning and Acting) "
        "extended this paradigm by interleaving thought traces with executable actions and "
        "environment observations, yielding a foundational perceive–reason–act loop [14]. "
        "Reflexion subsequently introduced an evaluator–reflector–actor cycle enabling agents "
        "to learn from failure through verbal reinforcement cues without weight updates [15].",
    )

    add_subsection_heading(doc, "B. Tool Use and Retrieval")
    add_body(
        doc,
        "Toolformer demonstrated that LLMs can self-supervise API invocation patterns, "
        "selecting when and how to call external utilities [16]. Retrieval-augmented generation "
        "(RAG) addresses parametric knowledge limitations by injecting retrieved documents "
        "into the agent context window [17]. In production systems, function calling and "
        "structured JSON schemas have become standard interfaces between LLM planners and "
        "deterministic backends [18]. Surveys note that tool reliability, schema adherence, "
        "and error recovery remain primary bottlenecks [8], [19].",
    )

    add_subsection_heading(doc, "C. Memory and State Management")
    add_body(
        doc,
        "Long-horizon tasks expose the finite context window as a fundamental constraint. "
        "MemGPT and related architectures externalize memory into tiered stores analogous "
        "to operating-system virtual memory, paging relevant history in and out of the "
        "active context [20]. Frameworks such as LangGraph provide explicit state machines "
        "with checkpointing, enabling recovery, human-in-the-loop approval gates, and "
        "auditable execution traces [21]. Persistent state is increasingly regarded as a "
        "prerequisite for enterprise-grade agentic deployments [19].",
    )

    add_subsection_heading(doc, "D. Multi-Agent Coordination")
    add_body(
        doc,
        "Single-agent architectures suffice for narrowly scoped tasks; complex workflows "
        "motivate multi-agent systems (MAS) in which specialized agents assume roles such "
        "as planner, coder, critic, or domain expert. Wu et al. [22] introduced AutoGen, "
        "an event-driven conversational framework wherein agents negotiate task progress "
        "through structured message passing. MetaGPT encodes software-development standard "
        "operating procedures (SOPs) as role prompts [23], while MegaAgent [24] argues "
        "that rigid SOPs limit scalability and proposes dynamic agent generation with "
        "parallel task execution—scaling to hundreds of agents in policy simulation "
        "benchmarks. Comparative analyses highlight trade-offs among conversational "
        "(AutoGen), graph-based (LangGraph), and role-crew (CrewAI) orchestration styles [6], [25].",
    )

    # IV. FRAMEWORKS
    add_section_heading(doc, "IV. REPRESENTATIVE FRAMEWORKS AND PLATFORMS")
    add_body(
        doc,
        "Table I summarizes widely cited agentic AI frameworks, synthesized from multiple "
        "2025 surveys and framework documentation [6], [19], [25].",
    )

    add_table_caption(doc, "TABLE I", "COMPARISON OF PROMINENT AGENTIC AI FRAMEWORKS")

    table = doc.add_table(rows=6, cols=4)
    table.style = "Table Grid"
    headers = ["Framework", "Paradigm", "Strengths", "Limitations"]
    rows = [
        ["ReAct [14]", "Thought–action loop", "Interpretable traces", "No persistence/MAS"],
        ["AutoGPT [26]", "Goal decomposition", "Pioneered autonomy", "Cost; instability"],
        ["AutoGen [22]", "Conversational MAS", "Flexible dialogues", "Coordination overhead"],
        ["LangGraph [21]", "Stateful graph", "Checkpointing; HITL", "Learning curve"],
        ["CrewAI [27]", "Role-based crews", "Rapid prototyping", "Weak cyclic flows"],
    ]
    for i, h in enumerate(headers):
        style_table_cell(table.rows[0].cells[i], h, bold=True, size=9)
    for r_idx, row in enumerate(rows):
        for c_idx, val in enumerate(row):
            style_table_cell(table.rows[r_idx + 1].cells[c_idx], val, size=8)

    doc.add_paragraph()  # spacing after table

    add_body(
        doc,
        "Recent survey work on agentic reasoning frameworks proposes a unified formal "
        "taxonomy classifying systems as single-agent, tool-based, or multi-agent methods, "
        "and maps each class to dominant application scenarios [12]. The fragmentation of "
        "communication protocols, observability standards, and benchmark suites across "
        "frameworks is identified as a systemic barrier to interoperability [19], [28].",
    )

    # V. APPLICATIONS
    add_section_heading(doc, "V. APPLICATION DOMAINS")
    add_body(
        doc,
        "Agentic AI has been deployed across diverse verticals. In software engineering, "
        "systems such as SWE-Agent demonstrate ReAct-style agents equipped with specialized "
        "computer interfaces for repository navigation and patch generation [29]. Healthcare "
        "applications include clinical decision support and literature synthesis, though "
        "surveys caution that hallucination and accountability risks are amplified in "
        "high-stakes settings [8], [30]. Scientific discovery pipelines employ multi-agent "
        "laboratories for hypothesis generation, experiment design, and peer critique [31]. "
        "Additional domains surveyed include social simulation, economics, robotics, and "
        "cloud operations [1], [12], [32].",
    )

    # VI. EVALUATION AND CHALLENGES
    add_section_heading(doc, "VI. EVALUATION METHODOLOGIES AND OPEN CHALLENGES")
    add_body(
        doc,
        "Evaluation of agentic systems extends beyond single-turn accuracy. Benchmarks such "
        "as AgentBench, WebArena, and SWE-bench assess multi-step tool use, web navigation, "
        "and code repair respectively [1], [33]. Emerging critiques argue that leaderboard "
        "metrics underweight cost, latency, stability under distribution shift, and "
        "multi-agent coordination failure modes [11], [28].",
    )

    add_subsection_heading(doc, "A. Reliability and Error Propagation")
    add_body(
        doc,
        "A central finding across 2025 surveys is error compounding: a single hallucinated "
        "tool argument or misread observation can cascade through subsequent reasoning steps, "
        "particularly in long-horizon autonomous loops [11], [28]. Diagnostic frameworks "
        "such as AgenTracer attribute failures to specific agents or pipeline stages, "
        "supporting targeted debugging [34]. Proposed mitigations include ReAct-style "
        "grounding, RAG for factual anchoring, verifier models, and human oversight checkpoints [5], [17].",
    )

    add_subsection_heading(doc, "B. Safety, Security, and Governance")
    add_body(
        doc,
        "Agentic systems introduce expanded attack surfaces: prompt injection via tool "
        "outputs, unauthorized API actions, and emergent multi-agent behaviors not present "
        "in single-model deployments [35]. Surveys call for formal verification of action "
        "policies, sandboxed execution environments, and traceable provenance of agent "
        "decisions [1], [36]. Governance frameworks must address liability allocation when "
        "autonomous agents act on behalf of organizations or individuals [30].",
    )

    add_subsection_heading(doc, "C. Scalability and Standardization")
    add_body(
        doc,
        "As agent populations grow, manual orchestration becomes infeasible. Research "
        "directions include LLM-as-judge meta-controllers, decentralized coordination "
        "protocols, and cloud-native architectures for elastic agent scaling [6], [24]. "
        "Standardization of agent-to-agent (A2A) and model-context protocols is an active "
        "industry effort aimed at reducing framework lock-in [19].",
    )

    # VII. FUTURE DIRECTIONS
    add_section_heading(doc, "VII. FUTURE RESEARCH DIRECTIONS")
    add_body(
        doc,
        "Synthesizing across surveyed literature, we identify six priority research directions: "
        "(1) unified evaluation suites capturing reliability, efficiency, and safety jointly; "
        "(2) neuro-symbolic hybrids combining LLM flexibility with verifiable planning; "
        "(3) lifelong memory architectures supporting continual learning without catastrophic "
        "forgetting; (4) formal methods for multi-agent coordination and deadlock prevention; "
        "(5) privacy-preserving agent collaboration in federated settings; and (6) human-agent "
        "teaming models that calibrate autonomy to task risk [1], [5], [12], [36]. The "
        "transition from demonstrative prototypes to dependable infrastructure—as emphasized "
        "in IEEE-affiliated discourse on autonomous LLM agents—will require convergent "
        "progress across all six axes [32].",
    )

    # VIII. CONCLUSION
    add_section_heading(doc, "VIII. CONCLUSION")
    add_body(
        doc,
        "Agentic AI represents one of the most active frontiers in artificial intelligence "
        "research. The literature documents a rapid progression from ReAct-style reasoning-action "
        "loops to sophisticated multi-agent ecosystems capable of parallel task execution at "
        "scale. Foundational surveys provide methodological taxonomies [1], [10], [12], while "
        "applied studies demonstrate transformative potential across software, science, and "
        "operations. Yet significant gaps persist in standardized evaluation, error attribution, "
        "security guarantees, and explainability. Addressing these gaps is essential for "
        "translating laboratory advances into trustworthy real-world systems.",
    )

    # REFERENCES (IEEE: smaller font, hanging indent)
    add_section_heading(doc, "REFERENCES")

    references = [
        'J. Luo et al., "Large language model agent: A survey on methodology, applications and challenges," IEEE Trans. Pattern Anal. Mach. Intell., early access, 2025.',
        'Z. Xi et al., "The rise and potential of large language model based agents: A survey," Sci. China Inf. Sci., vol. 68, no. 2, 2025.',
        'L. Wang et al., "A survey on large language model based autonomous agents," Front. Comput. Sci., vol. 18, no. 6, 2024.',
        'H. Liu et al., "AgentBench: Evaluating LLMs as agents," in Proc. Int. Conf. Learn. Represent. (ICLR), 2024.',
        'A. K. Singh et al., "AI agents vs. agentic AI: A conceptual taxonomy, applications and challenges," arXiv:2505.10468, 2025.',
        'V. Piccialli et al., "Agentic AI: A comprehensive survey of architectures, applications, and future directions," Artif. Intell. Rev., vol. 58, 2025.',
        'M. Wooldridge, An Introduction to MultiAgent Systems, 2nd ed. Hoboken, NJ, USA: Wiley, 2009.',
        'M. Kasirzadeh and S. Gabriel, "From language to action: A review of LLMs as autonomous agents and tool users," arXiv:2508.17281, 2025.',
        'J. Luo et al., "Awesome agent papers," GitHub, 2025. [Online]. Available: https://github.com/luo-junyu/Awesome-Agent-Papers',
        'M. Plaat et al., "Agentic large language models, a survey," arXiv:2503.23037, 2025.',
        'B. Nambiar, "Error analysis and evolution in agentic AI: A 2025 research survey," Medium, 2025.',
        'Y. Xu et al., "LLM-based agentic reasoning frameworks: A survey from methods to scenarios," arXiv:2508.17692, 2025.',
        'J. Wei et al., "Chain-of-thought prompting elicits reasoning in large language models," in Proc. Adv. Neural Inf. Process. Syst. (NeurIPS), 2022, pp. 24824-24837.',
        'S. Yao et al., "ReAct: Synergizing reasoning and acting in language models," in Proc. Int. Conf. Learn. Represent. (ICLR), 2023.',
        'N. Shinn et al., "Reflexion: Language agents with verbal reinforcement learning," in Proc. Adv. Neural Inf. Process. Syst. (NeurIPS), 2023.',
        'T. Schick et al., "Toolformer: Language models can teach themselves to use tools," in Proc. Adv. Neural Inf. Process. Syst. (NeurIPS), 2023.',
        'P. Lewis et al., "Retrieval-augmented generation for knowledge-intensive NLP tasks," in Proc. Adv. Neural Inf. Process. Syst. (NeurIPS), 2020, pp. 9459-9474.',
        'OpenAI, "Function calling and other API updates," OpenAI Blog, Jun. 2023.',
        'S. Mohammadi et al., "Agentic AI frameworks: Architectures, protocols, and design challenges," arXiv:2508.13742, 2025.',
        'C. Packer et al., "MemGPT: Towards LLMs as operating systems," arXiv:2310.08560, 2023.',
        'LangChain Inc., "LangGraph documentation," 2024. [Online]. Available: https://langchain-ai.github.io/langgraph/',
        'Q. Wu et al., "AutoGen: Enabling next-gen LLM applications via multi-agent conversation," arXiv:2308.08155, 2023.',
        'S. Hong et al., "MetaGPT: Meta programming for multi-agent collaborative framework," in Proc. Int. Conf. Learn. Represent. (ICLR), 2024.',
        'Q. Wang et al., "MegaAgent: A large-scale autonomous LLM-based multi-agent system," in Findings ACL, 2025.',
        'A. Acharya et al., "A survey of agentic AI, multi-agent systems, and multimodal frameworks," 2025.',
        'T. Richards, "Auto-GPT," GitHub, 2023. [Online]. Available: https://github.com/Significant-Gravitas/Auto-GPT',
        'J. Moura, "CrewAI framework," 2024. [Online]. Available: https://www.crewai.com/',
        'Y. Zhang et al., "From LLM reasoning to autonomous AI agents: A comprehensive review," arXiv:2504.19678, 2025.',
        'J. Yang et al., "SWE-agent: Agent-computer interfaces enable automated software engineering," in Proc. NeurIPS, 2024.',
        'S. V. Albadawy et al., "Agentic AI systems in the age of generative models," Artif. Intell. Rev., 2025.',
        'C. Lu et al., "The AI scientist: Towards fully automated open-ended scientific discovery," arXiv:2408.06292, 2024.',
        'IEEE Comput. Soc., "Autonomous AI agents: Leveraging LLMs for adaptive decision-making," IEEE Tech. News, 2024.',
        'S. Zhou et al., "WebArena: A realistic web environment for building autonomous agents," in Proc. ICLR, 2024.',
        'L. Chen et al., "AgenTracer: Who is inducing failure in LLM agentic systems?" arXiv:2509.03318, 2025.',
        'Y. Deng et al., "Agent security: Survey of attacks, defenses, and future directions," arXiv:2501.14037, 2025.',
        'Z. Guo et al., "A research landscape of agentic AI and LLMs," Appl. Sci., vol. 15, no. 16, 2025.',
    ]

    for i, ref in enumerate(references, 1):
        rp = doc.add_paragraph()
        rp.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        rp.paragraph_format.left_indent = Inches(0.18)
        rp.paragraph_format.first_line_indent = Inches(-0.18)
        rp.paragraph_format.space_after = Pt(1)
        rr = rp.add_run(f"[{i}] {ref}")
        set_run_font(rr, size=REF_SIZE)

    doc.save(OUTPUT)
    return OUTPUT


if __name__ == "__main__":
    path = build_document()
    print(f"IEEE-formatted literature review saved to: {path}")
