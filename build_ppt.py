"""
Build PPT: The Role of Knowledge Base in LLM Harness Engineering
Conference Invited Talk - May 2026

Outline:
  1. Background — LLM use, building domain/task-specific agents
  2. LLM Harness Engineering — context, prompt, knowledge, decomposition
  3. Case: Apple Traceability Agent
  4. Case: Agriculture Compliance Audit (ACA) Agent
  5. Conclusion & Future Work
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

# ── Colour palette ───────────────────────────────────────────────────────────
DARK_NAVY   = RGBColor(0x0D, 0x1B, 0x2A)
ACCENT_BLUE = RGBColor(0x1E, 0x90, 0xFF)
ACCENT_TEAL = RGBColor(0x00, 0xC9, 0xB1)
ACCENT_GREEN= RGBColor(0x2E, 0x7D, 0x32)
ACCENT_AMBER= RGBColor(0xF5, 0x7F, 0x17)
LIGHT_GRAY  = RGBColor(0xF2, 0xF4, 0xF8)
WHITE       = RGBColor(0xFF, 0xFF, 0xFF)
MID_GRAY    = RGBColor(0x55, 0x65, 0x77)
BOX_BLUE    = RGBColor(0x1A, 0x3A, 0x5C)
BOX_GREEN   = RGBColor(0x1B, 0x5E, 0x20)
BOX_AMBER   = RGBColor(0x7B, 0x4A, 0x00)
PALE_GREEN  = RGBColor(0xE8, 0xF5, 0xE9)
PALE_AMBER  = RGBColor(0xFF, 0xF8, 0xE1)

prs = Presentation()
prs.slide_width  = Inches(13.33)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]


# ── Core helpers ─────────────────────────────────────────────────────────────

def rect(slide, l, t, w, h, fill=None, line=None, lw=0.5):
    s = slide.shapes.add_shape(1, Inches(l), Inches(t), Inches(w), Inches(h))
    if fill:
        s.fill.solid(); s.fill.fore_color.rgb = fill
    else:
        s.fill.background()
    if line:
        s.line.color.rgb = line; s.line.width = Pt(lw)
    else:
        s.line.fill.background()
    return s


def txt(slide, text, l, t, w, h,
        size=16, bold=False, color=WHITE,
        align=PP_ALIGN.LEFT, italic=False, wrap=True):
    b = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    b.word_wrap = wrap
    tf = b.text_frame; tf.word_wrap = wrap
    p = tf.paragraphs[0]; p.alignment = align
    r = p.add_run()
    r.text = text
    r.font.size = Pt(size); r.font.bold = bold
    r.font.italic = italic; r.font.color.rgb = color
    return b


def notes(slide, text):
    slide.notes_slide.notes_text_frame.text = text


def title_bar(slide, title, size=27, color=DARK_NAVY, accent=ACCENT_BLUE):
    rect(slide, 0, 0, 13.33, 7.5, fill=LIGHT_GRAY)
    rect(slide, 0, 0, 13.33, 1.08, fill=color)
    txt(slide, title, 0.3, 0.14, 12.7, 0.82,
        size=size, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
    rect(slide, 0, 1.08, 13.33, 0.05, fill=accent)


def section_divider(prs, number, section_title, subtitle="", color=DARK_NAVY, accent=ACCENT_BLUE):
    """Full-bleed section divider slide."""
    s = prs.slides.add_slide(BLANK)
    rect(s, 0, 0, 13.33, 7.5, fill=color)
    rect(s, 0, 3.1, 13.33, 0.07, fill=accent)
    txt(s, number, 0.6, 0.6, 3.0, 1.5,
        size=72, bold=True, color=RGBColor(0xFF,0xFF,0xFF), align=PP_ALIGN.LEFT)
    txt(s, section_title, 0.6, 1.9, 12.0, 1.4,
        size=36, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
    if subtitle:
        txt(s, subtitle, 0.6, 3.3, 12.0, 0.75,
            size=19, color=accent, align=PP_ALIGN.LEFT, italic=True)
    return s


def bullets(prs, title, items, bar_color=DARK_NAVY, accent=ACCENT_BLUE, note=""):
    s = prs.slides.add_slide(BLANK)
    title_bar(s, title, color=bar_color, accent=accent)
    b = s.shapes.add_textbox(Inches(0.45), Inches(1.28), Inches(12.4), Inches(6.0))
    b.word_wrap = True; tf = b.text_frame; tf.word_wrap = True
    for i, (lv, text) in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.level = lv
        p.space_before = Pt(8 if lv == 0 else 3)
        r = p.add_run()
        r.text = ("• " if lv == 0 else "    ‒ ") + text
        r.font.size = Pt(19 if lv == 0 else 16)
        r.font.bold = (lv == 0)
        r.font.color.rgb = DARK_NAVY if lv == 0 else MID_GRAY
    if note:
        notes(s, note)
    return s


def box(slide, label, body, l, t, w, h,
        hdr_color=BOX_BLUE, body_fill=WHITE,
        lbl_size=13, body_size=12.5, body_color=DARK_NAVY):
    rect(slide, l, t, w, 0.4, fill=hdr_color)
    txt(slide, label, l+0.07, t+0.05, w-0.14, 0.33,
        size=lbl_size, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    rect(slide, l, t+0.4, w, h-0.4, fill=body_fill,
         line=MID_GRAY, lw=0.4)
    txt(slide, body, l+0.1, t+0.47, w-0.2, h-0.56,
        size=body_size, color=body_color, align=PP_ALIGN.LEFT, wrap=True)


# ════════════════════════════════════════════════════════════════════════════
# SLIDE 1 — TITLE
# ════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
rect(s, 0, 0, 13.33, 7.5, fill=DARK_NAVY)
rect(s, 0, 2.8, 13.33, 0.07, fill=ACCENT_BLUE)
rect(s, 0.6, 6.1, 12.13, 0.06, fill=ACCENT_TEAL)

txt(s, "The Role of Knowledge Base",
    0.6, 0.55, 12.0, 1.05, size=42, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
txt(s, "in LLM Harness Engineering",
    0.6, 1.52, 12.0, 1.0, size=42, bold=True, color=ACCENT_BLUE, align=PP_ALIGN.CENTER)
txt(s, "Invited Talk  ·  International Conference  ·  May 2026",
    0.6, 2.94, 12.0, 0.6, size=18, color=LIGHT_GRAY, align=PP_ALIGN.CENTER)
txt(s, "Paulo  ·  Federation University Australia",
    0.6, 3.65, 12.0, 0.65, size=17, color=WHITE, align=PP_ALIGN.CENTER, italic=True)

# 5 topic pills
pills = ["Background", "Harness Engineering", "Apple Traceability", "Agri Compliance Audit", "Conclusion"]
pill_colors = [ACCENT_BLUE, BOX_BLUE, ACCENT_GREEN, ACCENT_AMBER, ACCENT_TEAL]
pw, ph, py = 2.2, 0.42, 4.65
for i, (pill, pc) in enumerate(zip(pills, pill_colors)):
    px = 0.35 + i * 2.53
    rect(s, px, py, pw, ph, fill=pc)
    txt(s, pill, px, py+0.05, pw, ph-0.08,
        size=11, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

txt(s, "Research: AI · Knowledge Engineering · Intelligent Agents",
    0.6, 6.62, 12.0, 0.55, size=12, color=MID_GRAY, align=PP_ALIGN.CENTER)

notes(s,
    "Welcome. Thank you for the invitation.\n\n"
    "This talk grows out of two years of building domain-specific LLM agents at Federation University "
    "in partnership with industry. The central question driving the work: how do you take a general-purpose "
    "LLM and make it reliably useful for a specific domain task?\n\n"
    "The answer is not just a better model. It is disciplined engineering — and the knowledge base "
    "is at the heart of that engineering.\n\n"
    "I'll cover the conceptual framework, then show two concrete agent systems we built: "
    "one for apple supply-chain traceability and one for agricultural compliance auditing."
)


# ════════════════════════════════════════════════════════════════════════════
# SLIDE 2 — AGENDA
# ════════════════════════════════════════════════════════════════════════════
s2 = prs.slides.add_slide(BLANK)
title_bar(s2, "Agenda")

agenda = [
    ("01", "Background",              "LLM use landscape; why domain/task-specific agents?",   ACCENT_BLUE),
    ("02", "LLM Harness Engineering", "Context · Prompt · Knowledge · Task decomposition",     BOX_BLUE),
    ("03", "Apple Traceability Agent","End-to-end case: KB-grounded traceability queries",     ACCENT_GREEN),
    ("04", "Agri Compliance Agent",   "End-to-end case: document-heavy audit automation",      ACCENT_AMBER),
    ("05", "Conclusion & Future Work","Lessons learned; open challenges; what's next",         ACCENT_TEAL),
]

for i, (num, title, sub, color) in enumerate(agenda):
    top = 1.25 + i * 1.16
    rect(s2, 0.3, top, 0.65, 0.85, fill=color)
    txt(s2, num, 0.3, top+0.15, 0.65, 0.55,
        size=20, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    rect(s2, 0.98, top, 11.98, 0.85, fill=WHITE, line=MID_GRAY, lw=0.3)
    txt(s2, title, 1.1, top+0.06, 3.8, 0.42, size=17, bold=True, color=DARK_NAVY)
    txt(s2, sub,   5.1, top+0.06, 7.6, 0.75, size=14, color=MID_GRAY, italic=True)

notes(s2,
    "Quick roadmap. Total time ~45 min + 15 min Q&A.\n"
    "Sections 3 & 4 (the two cases) are the heart of the talk — ~25 min combined.\n"
    "Section 2 sets the theoretical framework that makes the cases legible."
)


# ════════════════════════════════════════════════════════════════════════════
# SECTION 1 DIVIDER
# ════════════════════════════════════════════════════════════════════════════
section_divider(prs, "01", "Background",
                "LLM use landscape & the case for domain/task-specific agents",
                color=DARK_NAVY, accent=ACCENT_BLUE)


# ════════════════════════════════════════════════════════════════════════════
# SLIDE — LLM Landscape
# ════════════════════════════════════════════════════════════════════════════
bullets(prs, "The LLM Landscape — Where We Are", [
    (0, "General-purpose LLMs have crossed a capability threshold"),
    (1, "GPT-4o, Claude 3.x, Gemini 2.x, Llama 3 — all capable of complex reasoning"),
    (1, "Accessible via API — no ML expertise required to use them"),
    (1, "Cost has dropped ~100× in 3 years; latency now < 2 s for most queries"),
    (0, "The dominant use pattern is shifting: chat → agents"),
    (1, "Agents perceive context, reason, plan, and take actions in a loop"),
    (1, "Single-turn Q&A → multi-step autonomous task execution"),
    (0, "But general LLMs have a fundamental problem for professional use"),
    (1, "No knowledge of YOUR domain, YOUR data, YOUR rules"),
    (1, "Hallucination in domain-specific queries remains high (~20–40%)"),
    (1, "No ability to act on YOUR systems (databases, APIs, workflows)"),
], note=(
    "Set the context. The audience likely knows LLMs exist — the question is: "
    "why isn't a general LLM good enough?\n\n"
    "Key stat: in our agricultural domain testing, GPT-4o gave correct answers on general "
    "farming questions 78% of the time — but on Australian-specific compliance regulations it "
    "dropped to 41%. The gap IS the domain knowledge problem.\n\n"
    "Transition: to close that gap, we build domain/task-specific agents."
))


# ════════════════════════════════════════════════════════════════════════════
# SLIDE — Why Domain/Task-Specific Agents
# ════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
title_bar(s, "Why Build Domain/Task-Specific Agents?")

cols = [
    ("General LLM\n(off-the-shelf)",
     "✗  No domain knowledge\n✗  No access to your data\n✗  Cannot follow your rules\n✗  Hallucination ~20–40%\n✗  No audit trail\n✗  No workflow integration",
     SOFT_RED := RGBColor(0xFF,0xEB,0xEE), RGBColor(0xC6,0x28,0x28)),
    ("Domain/Task-Specific\nAgent",
     "✓  Grounded in your KB\n✓  Reads your data & docs\n✓  Follows your rules & policies\n✓  Hallucination < 5% (with guardrails)\n✓  Full audit trail\n✓  Integrated into your workflow",
     PALE_GREEN, ACCENT_GREEN),
]

for i, (label, body, bg, hdr) in enumerate(cols):
    lx = 0.4 + i * 6.4
    box(s, label, body, lx, 1.3, 6.0, 5.5,
        hdr_color=hdr, body_fill=bg, lbl_size=16, body_size=15)

txt(s, "→  The agent is a general LLM + domain harness. The harness does the heavy lifting.",
    0.4, 7.0, 12.5, 0.38,
    size=14, italic=True, color=MID_GRAY, align=PP_ALIGN.CENTER)

notes(s,
    "This is the core motivation slide. Make the contrast visceral.\n\n"
    "Real example: a farmer asks 'Am I compliant with the 2024 Hort Innovation pesticide standards?' "
    "A general LLM gives a plausible-sounding answer but cites wrong thresholds. "
    "Our domain agent retrieves the exact standard, checks the farm's spray records, "
    "and produces a line-by-line compliance report.\n\n"
    "The hallucination stat (< 5%) comes from our ACA agent evaluation — "
    "achieved by combining RAG + faithfulness guardrail. Will explain in Section 4."
)


# ════════════════════════════════════════════════════════════════════════════
# SECTION 2 DIVIDER
# ════════════════════════════════════════════════════════════════════════════
section_divider(prs, "02", "LLM Harness Engineering",
                "Context engineering · Prompt engineering · Domain knowledge · Task decomposition",
                color=BOX_BLUE, accent=ACCENT_BLUE)


# ════════════════════════════════════════════════════════════════════════════
# SLIDE — What Is a Harness?
# ════════════════════════════════════════════════════════════════════════════
bullets(prs, "What Is LLM Harness Engineering?", [
    (0, "Definition: the discipline of wrapping an LLM in a controlled system to make it reliable for a specific purpose"),
    (1, "The LLM is the reasoning engine — the harness is everything around it"),
    (1, "Analogy: an F1 engine needs a chassis, steering, tyres, and pit crew to win races"),
    (0, "Four engineering dimensions of a harness"),
    (1, "① Context engineering   — what goes into the context window, and how"),
    (1, "② Prompt engineering    — how we instruct the LLM to reason and respond"),
    (1, "③ Domain/task knowledge — the KB: facts, rules, documents, ontologies"),
    (1, "④ Task decomposition    — breaking complex tasks into manageable agent steps"),
    (0, "These four dimensions interact — poor KB undermines good prompts; "
        "poor decomposition wastes good context"),
], bar_color=BOX_BLUE, note=(
    "The harness metaphor is useful: it both enables AND constrains.\n"
    "A harness stops a horse from going wherever it wants while also channelling its power usefully.\n\n"
    "Transition: walk through each of the four dimensions in the next four slides."
))


# ════════════════════════════════════════════════════════════════════════════
# SLIDE — Context Engineering
# ════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
title_bar(s, "② Context Engineering", color=BOX_BLUE)

# Context window diagram
rect(s, 0.3, 1.25, 12.73, 4.9, fill=WHITE, line=ACCENT_BLUE, lw=1.2)
txt(s, "THE CONTEXT WINDOW", 0.3, 1.25, 12.73, 0.4,
    size=12, bold=True, color=ACCENT_BLUE, align=PP_ALIGN.CENTER)

context_blocks = [
    ("System Prompt\n(persona, rules,\noutput format)",   BOX_BLUE,    0.45, 1.75, 2.4, 3.8),
    ("Retrieved KB\nChunks\n(RAG output)",                 ACCENT_GREEN, 2.95, 1.75, 2.6, 3.8),
    ("Task-Specific\nInstructions\n& Examples",            ACCENT_AMBER, 5.65, 1.75, 2.5, 3.8),
    ("User Query /\nCurrent Task\nInput",                  ACCENT_BLUE,  8.25, 1.75, 2.2, 3.8),
    ("Conversation\nHistory\n(if needed)",                 BOX_BLUE,    10.55, 1.75, 2.35, 3.8),
]

for label, color, l, t, w, h in context_blocks:
    rect(s, l, t, w, h, fill=color)
    txt(s, label, l+0.05, t+0.8, w-0.1, h-1.0,
        size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

txt(s, "Context engineering determines WHAT the LLM knows at inference time — it is the most impactful lever.",
    0.3, 6.28, 12.73, 0.45, size=14, italic=True, color=MID_GRAY, align=PP_ALIGN.CENTER)

txt(s,
    "Key decisions:  • What to include vs. exclude  "
    "• Order of blocks (recency bias)  "
    "• Compression / summarisation  "
    "• Token budget management",
    0.3, 6.72, 12.73, 0.52, size=13, color=DARK_NAVY, align=PP_ALIGN.CENTER, wrap=True)

notes(s,
    "Context engineering is the most underrated skill in LLM systems.\n\n"
    "The LLM can only reason on what is IN its context window. "
    "Whatever is missing cannot be compensated by a better model.\n\n"
    "Key engineering decisions:\n"
    "1. What to retrieve from the KB — quality of retrieval determines quality of answer\n"
    "2. Where to place it in the window — LLMs have recency and primacy bias\n"
    "3. How much — more context isn't always better; irrelevant chunks confuse the model\n"
    "4. Token budget — every token costs money and latency; compress where possible\n\n"
    "In our Apple Traceability agent, putting the traceability schema FIRST in the context "
    "reduced errors by 28% compared to putting it after the query."
)


# ════════════════════════════════════════════════════════════════════════════
# SLIDE — Prompt Engineering
# ════════════════════════════════════════════════════════════════════════════
bullets(prs, "② Prompt Engineering", [
    (0, "Prompt engineering controls HOW the LLM reasons, not just WHAT it knows"),
    (0, "System prompt — the agent's constitution"),
    (1, "Persona: 'You are an expert agricultural compliance auditor...'"),
    (1, "Rules: what to do, what NOT to do, escalation conditions"),
    (1, "Output format: structured JSON, markdown report, single score"),
    (0, "Reasoning patterns"),
    (1, "Chain-of-Thought (CoT): 'Think step by step before answering'"),
    (1, "ReAct: Reason → Act → Observe → Reason loop (for agents)"),
    (1, "Self-consistency: generate N answers, take majority vote"),
    (0, "Few-shot examples — show the LLM the standard you expect"),
    (1, "Especially powerful for domain-specific output formats"),
    (1, "In our agents: 2–3 worked examples in the system prompt cut format errors by ~60%"),
], bar_color=BOX_BLUE, note=(
    "Prompt engineering is well known — don't dwell here. Key message:\n\n"
    "Prompts and KB are interdependent. A good prompt that says 'only use information "
    "from the provided context' is only as good as what's in the context.\n\n"
    "ReAct loop: this is the backbone of our two agent cases. "
    "The agent reasons about what it needs, calls a tool (KB lookup, API), "
    "observes the result, and reasons again. This is what makes it an AGENT not a chatbot."
))


# ════════════════════════════════════════════════════════════════════════════
# SLIDE — Domain/Task Knowledge (KB)
# ════════════════════════════════════════════════════════════════════════════
bullets(prs, "③ Domain / Task Knowledge — The Knowledge Base", [
    (0, "The KB is the agent's long-term, domain-specific memory"),
    (1, "What the LLM cannot know from training — YOUR data, YOUR rules, YOUR domain"),
    (0, "KB components in our agents"),
    (1, "Domain documents: standards, regulations, manuals, SOPs"),
    (1, "Structured data: databases, spreadsheets, forms, records"),
    (1, "Ontologies / taxonomies: formal concept hierarchies for the domain"),
    (1, "Procedural knowledge: step-by-step workflows, decision trees"),
    (0, "KB design principles"),
    (1, "Design for retrieval, not just storage — ask 'how will the agent find this?'"),
    (1, "Chunk with semantics in mind — a chunk should answer a coherent question"),
    (1, "Rich metadata enables hybrid filtering (e.g., by date, region, regulation number)"),
    (1, "Version your KB — stale knowledge is silent poison"),
], bar_color=BOX_BLUE, note=(
    "This is the intellectual core of the talk.\n\n"
    "Most teams focus on model selection and prompt tuning. "
    "In our experience, KB design is where the real quality lives.\n\n"
    "Design for retrieval: imagine the query before you chunk the document. "
    "If the document says 'Section 4.2: Pesticide Application Records' — "
    "chunk it so that a query about pesticide records retrieves exactly Section 4.2, "
    "not half of Section 4.1 and a footnote from Section 5.\n\n"
    "Version your KB: in the ACA agent, an Australian regulation was updated in Jan 2025. "
    "Our unversioned KB still had the 2023 version. The agent gave compliant verdicts "
    "for practices that were now non-compliant. Dangerous."
))


# ════════════════════════════════════════════════════════════════════════════
# SLIDE — Task Decomposition
# ════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
title_bar(s, "④ Task Decomposition — Breaking Complexity Into Agent Steps", color=BOX_BLUE)

# Flow diagram: complex task → subtasks → agent steps
rect(s, 0.3, 1.3, 3.0, 1.0, fill=BOX_BLUE)
txt(s, "Complex\nDomain Task", 0.3, 1.38, 3.0, 0.85,
    size=15, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

# Arrow
txt(s, "→", 3.35, 1.55, 0.5, 0.5, size=24, bold=True, color=ACCENT_BLUE, align=PP_ALIGN.CENTER)

subtasks = [
    ("Subtask 1\nKB Lookup",      ACCENT_BLUE,  3.9,  1.3),
    ("Subtask 2\nData Extraction", BOX_BLUE,     6.15, 1.3),
    ("Subtask 3\nRule Check",      ACCENT_GREEN, 8.4,  1.3),
    ("Subtask 4\nReport Draft",    ACCENT_AMBER, 10.65,1.3),
]
for label, color, lx, ty in subtasks:
    rect(s, lx, ty, 2.1, 1.0, fill=color)
    txt(s, label, lx, ty+0.1, 2.1, 0.82,
        size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    if lx < 10.65:
        txt(s, "→", lx+2.12, ty+0.28, 0.25, 0.45,
            size=18, bold=True, color=MID_GRAY, align=PP_ALIGN.CENTER)

# Decomposition principles
principles = [
    ("Single Responsibility",
     "Each subtask does ONE thing.\nAgent can retry, skip, or escalate a subtask independently.",
     ACCENT_BLUE),
    ("KB-Aware Steps",
     "Design subtasks around what the KB can answer.\nSubtask boundaries = KB query boundaries.",
     ACCENT_GREEN),
    ("Structured Handoff",
     "Output of each step is structured (JSON/schema).\nPrevents ambiguity between agent steps.",
     ACCENT_AMBER),
    ("Human-in-the-Loop",
     "Flag low-confidence steps for human review.\nDecomposition makes escalation precise.",
     BOX_BLUE),
]

for i, (title, body, color) in enumerate(principles):
    lx = 0.3 + i * 3.25
    box(s, title, body, lx, 2.65, 3.1, 2.5, hdr_color=color,
        body_fill=LIGHT_GRAY, lbl_size=13, body_size=12)

txt(s, "Decomposition turns an impossible single-prompt task into a sequence of tractable, verifiable steps.",
    0.3, 5.28, 12.73, 0.42, size=13, italic=True, color=MID_GRAY, align=PP_ALIGN.CENTER)

# ReAct loop note
rect(s, 0.3, 5.72, 12.73, 1.55, fill=WHITE, line=ACCENT_BLUE, lw=0.8)
txt(s, "ReAct Loop (Reasoning + Acting):", 0.5, 5.8, 4.0, 0.38,
    size=13, bold=True, color=DARK_NAVY)
txt(s,
    "Reason → decide which subtask/tool to invoke  →  Act (call tool/KB)  →  "
    "Observe result  →  Reason again  →  repeat until done or escalate",
    0.5, 6.18, 12.3, 0.95, size=13, color=DARK_NAVY, wrap=True)

notes(s,
    "Task decomposition is what separates a chatbot from an agent.\n\n"
    "A chatbot handles everything in one prompt. An agent breaks the task, "
    "executes each piece with the right tool/KB call, and assembles the result.\n\n"
    "The key design insight: subtask boundaries should align with KB query boundaries. "
    "If a subtask requires TWO different KB queries to answer, split it into two subtasks. "
    "This makes retrieval cleaner and errors easier to diagnose.\n\n"
    "ReAct loop: will show this concretely in both case studies."
)


# ════════════════════════════════════════════════════════════════════════════
# PATTERN 1 — RAG (detail slide)
# ════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
title_bar(s, "Pattern 1: Retrieval-Augmented Generation (RAG)", color=BOX_BLUE)

# Pipeline boxes
stages = [
    ("① Ingest",    "Chunk documents\nEmbed with model\nStore in vector DB"),
    ("② Query",     "User query\n→ embed in same\nvector space"),
    ("③ Retrieve",  "ANN search\nTop-k chunks\nreturned"),
    ("④ Augment",   "Inject chunks\ninto LLM prompt\nas context"),
    ("⑤ Generate",  "LLM answers\ngrounded on\nretrieved context"),
]
bw, bh = 2.18, 2.0
for i, (label, body) in enumerate(stages):
    lx = 0.28 + i * (bw + 0.22)
    box(s, label, body, lx, 1.25, bw, bh,
        hdr_color=[ACCENT_BLUE, BOX_BLUE, RGBColor(0x00,0x5F,0x9E),
                   RGBColor(0x00,0x7A,0xBE), ACCENT_TEAL][i],
        body_fill=WHITE, lbl_size=13, body_size=12)
    if i < 4:
        txt(s, "→", lx+bw+0.02, 1.7, 0.2, 0.5,
            size=18, bold=True, color=ACCENT_BLUE, align=PP_ALIGN.CENTER)

# RAG variants table
rect(s, 0.28, 3.42, 12.75, 0.38, fill=DARK_NAVY)
txt(s, "RAG Variants", 0.28, 3.44, 12.75, 0.34,
    size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

variants = [
    ("Naive RAG",    "Fixed chunks, single retrieval pass. Simple but brittle on complex queries."),
    ("Advanced RAG", "Query rewriting, re-ranking, hybrid BM25+vector search. Higher precision."),
    ("Modular RAG",  "Plug-and-play retrieval modules (routing, fusion, compression). Flexible pipeline."),
    ("Graph RAG",    "Retrieval over knowledge graphs. Handles multi-hop relational queries. [Edge et al., 2024]"),
]
vw = 12.75 / 4
for i, (vname, vdesc) in enumerate(variants):
    lx = 0.28 + i * vw
    bg = RGBColor(0xE8,0xF0,0xFE) if i % 2 == 0 else WHITE
    rect(s, lx, 3.8, vw - 0.04, 2.55, fill=bg, line=MID_GRAY, lw=0.3)
    txt(s, vname, lx+0.07, 3.86, vw-0.18, 0.38,
        size=13, bold=True, color=ACCENT_BLUE)
    txt(s, vdesc, lx+0.07, 4.24, vw-0.18, 2.0,
        size=12, color=DARK_NAVY, wrap=True)

txt(s, "Ref: Lewis et al. (2020) RAG — NeurIPS 2020  |  Gao et al. (2023) Survey of RAG — arXiv:2312.10997  |  Edge et al. (2024) Graph RAG — arXiv:2404.16130",
    0.28, 7.1, 12.75, 0.32, size=10, italic=True, color=MID_GRAY, align=PP_ALIGN.LEFT)

notes(s,
    "RAG is the most widely deployed KB integration pattern. Walk through the 5-stage pipeline.\n\n"
    "Stage 1 (Ingest — offline): Documents chunked (typically 256–1024 tokens), "
    "embedded using a model (e.g., text-embedding-3-large, BGE-M3), stored in a vector index.\n\n"
    "Stage 3 (Retrieve): Approximate nearest-neighbour (ANN) search. Typical k = 3–10. "
    "Quality here determines everything downstream.\n\n"
    "Naive RAG: works for simple factual queries. Fails when queries are ambiguous, "
    "multi-part, or require reasoning across multiple documents.\n\n"
    "Advanced RAG: query rewriting rewrites the user's question into a retrieval-optimised form. "
    "Re-ranking uses a cross-encoder to re-score retrieved chunks — significantly improves precision.\n\n"
    "Graph RAG (Microsoft, 2024): instead of flat text chunks, builds a knowledge graph from the corpus "
    "and retrieves subgraphs. Dramatically better for multi-hop reasoning. Used in our Apple Traceability case.\n\n"
    "Key reference: Lewis et al. (2020) coined the term RAG and showed retrieval-augmented models "
    "outperform parametric-only models on knowledge-intensive NLP tasks."
)


# ════════════════════════════════════════════════════════════════════════════
# PATTERN 2 — Tool-Augmented KB Lookup (detail slide)
# ════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
title_bar(s, "Pattern 2: Tool-Augmented KB Lookup", color=BOX_BLUE)

# Flow diagram
flow_items = [
    ("User Query",         DARK_NAVY,   0.3,  2.0,  2.2, 1.0),
    ("LLM Reasons:\nCall KB?",   BOX_BLUE,    2.85, 2.0,  2.2, 1.0),
    ("Tool Call →\nKB / API",    ACCENT_BLUE, 5.4,  2.0,  2.2, 1.0),
    ("Result\nReturned",         ACCENT_TEAL, 7.95, 2.0,  2.2, 1.0),
    ("LLM Continues\nReasoning", BOX_BLUE,    10.5, 2.0,  2.2, 1.0),
]
for i, (label, color, lx, ty, fw, fh) in enumerate(flow_items):
    rect(s, lx, ty, fw, fh, fill=color)
    txt(s, label, lx+0.07, ty+0.12, fw-0.14, fh-0.2,
        size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    if i < len(flow_items)-1:
        txt(s, "→", lx+fw+0.02, ty+0.28, 0.3, 0.45,
            size=18, bold=True, color=ACCENT_BLUE, align=PP_ALIGN.CENTER)

# Two columns: When to use / How it works
rect(s, 0.3, 3.25, 6.0, 3.9, fill=RGBColor(0xE8,0xF0,0xFE), line=ACCENT_BLUE, lw=0.6)
txt(s, "When to Use", 0.3, 3.25, 6.0, 0.38,
    size=14, bold=True, color=ACCENT_BLUE, align=PP_ALIGN.CENTER)
txt(s,
    "• Precise, structured data lookup (SQL, exact record)\n"
    "• LLM needs to decide WHEN to retrieve — not every query needs KB\n"
    "• Multi-tool scenarios: KB + calculator + web search in one agent\n"
    "• When retrieval is expensive — call only when necessary\n"
    "• Audit trail needed: tool call logs are explicit and inspectable",
    0.45, 3.68, 5.7, 3.3, size=13, color=DARK_NAVY, wrap=True)

rect(s, 6.7, 3.25, 6.35, 3.9, fill=RGBColor(0xE0,0xF7,0xFA), line=ACCENT_TEAL, lw=0.6)
txt(s, "How It Works (OpenAI / Anthropic Tool Use)", 6.7, 3.25, 6.35, 0.38,
    size=14, bold=True, color=ACCENT_TEAL, align=PP_ALIGN.CENTER)
txt(s,
    "• Define KB as a tool schema: name, description, input params\n"
    "• LLM output includes a tool_call block with arguments\n"
    "• Harness executes the tool (SQL query, vector search, API call)\n"
    "• Result returned as tool_result message → LLM resumes\n"
    "• Can chain: multiple tool calls in one reasoning turn",
    6.85, 3.68, 6.05, 3.3, size=13, color=DARK_NAVY, wrap=True)

txt(s, "Ref: OpenAI (2023) Function Calling  |  Anthropic (2024) Tool Use API  |  Schick et al. (2023) Toolformer — arXiv:2302.04761",
    0.3, 7.1, 12.75, 0.32, size=10, italic=True, color=MID_GRAY)

notes(s,
    "Key difference from RAG: in RAG the harness ALWAYS retrieves before the LLM speaks. "
    "In tool-augmented lookup, the LLM DECIDES whether and when to call the KB.\n\n"
    "This is more flexible — the LLM can answer simple queries from parametric knowledge "
    "and only call the KB when it genuinely needs external facts.\n\n"
    "How it works in practice:\n"
    "1. You define a function schema: {'name': 'search_batch_records', 'description': '...', 'parameters': {...}}\n"
    "2. The LLM returns a structured tool_call in its response\n"
    "3. Your harness executes the call and returns the result as a tool_result message\n"
    "4. The LLM continues its response with the retrieved data\n\n"
    "Toolformer (Schick et al., 2023): seminal paper showing LLMs can learn to use tools "
    "in a self-supervised way. Foundation for current tool-use APIs.\n\n"
    "In our ACA agent: tool call pattern used for the Structured Rules DB lookup — "
    "precise clause ID → requirement text retrieval where accuracy is critical."
)


# ════════════════════════════════════════════════════════════════════════════
# PATTERN 3 — Agent-Mediated KB Access (detail slide)
# ════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
title_bar(s, "Pattern 3: Agent-Mediated KB Access", color=BOX_BLUE)

# ReAct loop circular diagram (represented as sequential boxes with feedback arrow)
react_steps = [
    ("Reason",   "Analyse task state.\nWhat do I know?\nWhat do I need?",  ACCENT_BLUE),
    ("Act",      "Select & call tool:\nKB lookup / API /\ncalculator",     RGBColor(0x00,0x5F,0x9E)),
    ("Observe",  "Parse tool result.\nIs it sufficient?\nAny errors?",     ACCENT_TEAL),
    ("Reflect",  "Update reasoning.\nNext step or\nfinal answer?",         BOX_BLUE),
]
bw2, bh2 = 2.6, 2.1
gap2 = 0.5
start2 = 0.4
for i, (label, body, color) in enumerate(react_steps):
    lx = start2 + i * (bw2 + gap2)
    box(s, label, body, lx, 1.28, bw2, bh2,
        hdr_color=color, body_fill=WHITE, lbl_size=15, body_size=13)
    if i < 3:
        txt(s, "→", lx+bw2+0.05, 1.9, gap2-0.1, 0.5,
            size=20, bold=True, color=ACCENT_BLUE, align=PP_ALIGN.CENTER)

# Loop-back arrow label
txt(s, "↩  loop until task complete or escalate to human",
    0.4, 3.52, 12.5, 0.42, size=13, italic=True, color=MID_GRAY, align=PP_ALIGN.CENTER)

# Two columns: strengths / challenges
rect(s, 0.3, 4.08, 6.0, 3.08, fill=PALE_GREEN, line=ACCENT_GREEN, lw=0.6)
txt(s, "Strengths", 0.3, 4.08, 6.0, 0.38,
    size=14, bold=True, color=ACCENT_GREEN, align=PP_ALIGN.CENTER)
txt(s,
    "• Handles complex, multi-hop queries naturally\n"
    "• Can use multiple KB types in one reasoning chain\n"
    "• Self-corrects: observes bad results and retries with different strategy\n"
    "• Most capable pattern — approaches human research workflow",
    0.45, 4.5, 5.7, 2.5, size=13, color=DARK_NAVY, wrap=True)

rect(s, 6.7, 4.08, 6.35, 3.08, fill=RGBColor(0xFF,0xEB,0xEE), line=RGBColor(0xC6,0x28,0x28), lw=0.6)
txt(s, "Challenges", 6.7, 4.08, 6.35, 0.38,
    size=14, bold=True, color=RGBColor(0xC6,0x28,0x28), align=PP_ALIGN.CENTER)
txt(s,
    "• Slowest pattern: multiple LLM + KB calls per query\n"
    "• Most expensive: token usage scales with reasoning steps\n"
    "• Harder to predict and debug: non-deterministic paths\n"
    "• Risk of infinite loops — needs step limit and escalation guardrail",
    6.85, 4.5, 6.05, 2.5, size=13, color=DARK_NAVY, wrap=True)

txt(s, "Ref: Yao et al. (2022) ReAct — arXiv:2210.03629  |  Wang et al. (2024) Survey of LLM Agents — arXiv:2308.11432  |  LangGraph, AutoGen, CrewAI (2024)",
    0.3, 7.1, 12.75, 0.32, size=10, italic=True, color=MID_GRAY)

notes(s,
    "The ReAct loop (Yao et al., 2022) is the backbone of modern LLM agents.\n\n"
    "ReAct = Reasoning + Acting. The key insight: interleaving reasoning traces with "
    "tool-use actions makes agents far more robust than either pure reasoning or pure tool use.\n\n"
    "Reason: the LLM writes a thought — 'I need to find the spray records for batch AU-0847. "
    "I'll call the search_batch_records tool.'\n"
    "Act: tool call executed\n"
    "Observe: result returned, LLM reads it\n"
    "Reflect: 'The batch exists but the spray date is missing. I need to check the packhouse records.'\n"
    "→ loop\n\n"
    "This is the pattern used in BOTH our case studies for the complex subtasks.\n\n"
    "Practical tip for the audience: always set a max_steps limit (we use 8) and an "
    "escalation condition. Without these, agents can loop indefinitely on ambiguous queries.\n\n"
    "Frameworks: LangGraph gives you explicit graph-based control over the ReAct loop. "
    "AutoGen enables multi-agent variants where specialist agents collaborate."
)


# ════════════════════════════════════════════════════════════════════════════
# PATTERN 4 — KB-Grounded Prompt Templates (detail slide)
# ════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
title_bar(s, "Pattern 4: KB-Grounded Prompt Templates", color=BOX_BLUE)

# System prompt anatomy diagram
rect(s, 0.3, 1.28, 5.5, 5.9, fill=RGBColor(0xE8,0xF0,0xFE), line=ACCENT_BLUE, lw=0.8)
txt(s, "System Prompt Anatomy", 0.3, 1.28, 5.5, 0.38,
    size=13, bold=True, color=ACCENT_BLUE, align=PP_ALIGN.CENTER)

prompt_sections = [
    ("Persona & Role",         "You are an expert agricultural compliance auditor for Australian horticulture farms...",    DARK_NAVY,   0.45, 1.72, 5.2, 0.88),
    ("KB-Injected Rules",      "[DOMAIN RULES]\n• Freshcare v3.2 §8.4: spray records within 24h\n• GlobalGAP §CB.7.6: water source test quarterly\n[END RULES]",
                                BOX_BLUE,    0.45, 2.65, 5.2, 1.28),
    ("Output Format",          "Respond ONLY as JSON: {finding_id, clause, status, justification, action}",                ACCENT_TEAL, 0.45, 3.98, 5.2, 0.72),
    ("Behavioural Rules",      "• Cite a clause ID for every finding\n• If evidence is absent, status = INSUFFICIENT\n• Never infer beyond the provided records",
                                BOX_BLUE,    0.45, 4.75, 5.2, 1.08),
    ("Few-Shot Example",       "Query: [spray log gap]\nOutput: {finding: 7, clause: FC-8.4.1, status: NON_COMPLIANT...}",  RGBColor(0x1A,0x5C,0x3A), 0.45, 5.88, 5.2, 1.05),
]
for label, body, color, lx, ty, pw, ph in prompt_sections:
    rect(s, lx, ty, pw, ph, fill=color)
    txt(s, label + ":", lx+0.08, ty+0.05, pw-0.16, 0.3,
        size=11, bold=True, color=RGBColor(0xAA,0xD4,0xFF))
    txt(s, body, lx+0.08, ty+0.32, pw-0.16, ph-0.38,
        size=10.5, color=WHITE, wrap=True)

# Right column: when to use + trade-offs
rect(s, 6.2, 1.28, 6.85, 2.7, fill=PALE_GREEN, line=ACCENT_GREEN, lw=0.6)
txt(s, "When to Use", 6.2, 1.28, 6.85, 0.38,
    size=14, bold=True, color=ACCENT_GREEN, align=PP_ALIGN.CENTER)
txt(s,
    "• Domain rules are stable and small enough to fit in context\n"
    "• Lowest latency required (no runtime retrieval)\n"
    "• Consistent behaviour across sessions\n"
    "• Rules are curated by domain experts, not auto-retrieved",
    6.35, 1.7, 6.55, 2.15, size=13, color=DARK_NAVY, wrap=True)

rect(s, 6.2, 4.12, 3.2, 3.05, fill=RGBColor(0xFF,0xEB,0xEE), line=RGBColor(0xC6,0x28,0x28), lw=0.6)
txt(s, "Limitations", 6.2, 4.12, 3.2, 0.38,
    size=14, bold=True, color=RGBColor(0xC6,0x28,0x28), align=PP_ALIGN.CENTER)
txt(s,
    "• Token budget: large KBs\n  won't fit in one prompt\n"
    "• Static: no runtime update\n  without prompt rebuild\n"
    "• Stale risk if KB updates\n  and prompt is not refreshed",
    6.35, 4.55, 2.9, 2.45, size=12.5, color=DARK_NAVY, wrap=True)

rect(s, 9.55, 4.12, 3.5, 3.05, fill=RGBColor(0xE8,0xF5,0xE9), line=ACCENT_GREEN, lw=0.6)
txt(s, "Best Practices", 9.55, 4.12, 3.5, 0.38,
    size=14, bold=True, color=ACCENT_GREEN, align=PP_ALIGN.CENTER)
txt(s,
    "• Version the injected KB\n  block with a date stamp\n"
    "• Keep rules concise:\n  compress with structured\n  format, not prose\n"
    "• Combine with RAG:\n  static rules + dynamic\n  document retrieval",
    9.7, 4.55, 3.2, 2.45, size=12.5, color=DARK_NAVY, wrap=True)

txt(s, "Ref: Liu et al. (2023) Lost in the Middle — arXiv:2307.03172  |  Anthropic (2024) System Prompt Best Practices  |  Wei et al. (2022) Chain-of-Thought — NeurIPS 2022",
    0.3, 7.1, 12.75, 0.32, size=10, italic=True, color=MID_GRAY)

notes(s,
    "Pattern 4 is the simplest but often overlooked as 'just a system prompt'.\n\n"
    "The key insight: what you inject into the system prompt IS your knowledge base for that session. "
    "The engineering discipline is about what to inject, in what format, and in what order.\n\n"
    "The example shows our ACA agent's actual system prompt structure. "
    "The KB-Injected Rules section contains ~20 key regulatory rules extracted and compressed "
    "from the full standards. Not the full standards — a curated, compressed summary.\n\n"
    "Lost in the Middle (Liu et al., 2023): important finding — LLMs perform worst on information "
    "placed in the middle of long contexts. Put the most important KB rules at the START and END "
    "of the context, never in the middle.\n\n"
    "Combining patterns: in practice, Pattern 4 is almost always combined with Pattern 1 or 2. "
    "The system prompt holds stable domain rules; RAG retrieves case-specific evidence at runtime. "
    "This hybrid is what we use in both our agent cases."
)


# ════════════════════════════════════════════════════════════════════════════
# REFERENCES
# ════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
title_bar(s, "References", color=DARK_NAVY, accent=ACCENT_BLUE)

refs = [
    ("RAG & Retrieval",
     "Lewis, P. et al. (2020). Retrieval-Augmented Generation for Knowledge-Intensive NLP Tasks. NeurIPS 2020.\n"
     "Gao, Y. et al. (2023). Retrieval-Augmented Generation for Large Language Models: A Survey. arXiv:2312.10997.\n"
     "Edge, D. et al. (2024). From Local to Global: A Graph RAG Approach. arXiv:2404.16130 (Microsoft Research).\n"
     "Liu, N. et al. (2023). Lost in the Middle: How Language Models Use Long Contexts. arXiv:2307.03172.",
     ACCENT_BLUE),
    ("Agents & Tool Use",
     "Yao, S. et al. (2022). ReAct: Synergizing Reasoning and Acting in Language Models. arXiv:2210.03629.\n"
     "Schick, T. et al. (2023). Toolformer: Language Models Can Teach Themselves to Use Tools. arXiv:2302.04761.\n"
     "Wang, L. et al. (2024). A Survey on Large Language Model-based Autonomous Agents. arXiv:2308.11432.\n"
     "Shinn, N. et al. (2023). Reflexion: Language Agents with Verbal Reinforcement Learning. NeurIPS 2023.",
     BOX_BLUE),
    ("LLM Harness & Prompt Engineering",
     "Wei, J. et al. (2022). Chain-of-Thought Prompting Elicits Reasoning in Large Language Models. NeurIPS 2022.\n"
     "White, J. et al. (2023). A Prompt Pattern Catalog to Enhance Prompt Engineering. arXiv:2302.11382.\n"
     "OpenAI (2023). Function Calling in the OpenAI API. openai.com/docs.\n"
     "Anthropic (2024). Tool Use and System Prompt Best Practices. docs.anthropic.com.",
     ACCENT_TEAL),
    ("Evaluation & Knowledge Bases",
     "Es, S. et al. (2023). RAGAS: Automated Evaluation of Retrieval Augmented Generation. arXiv:2309.15217.\n"
     "Pan, S. et al. (2023). Unifying Large Language Models and Knowledge Graphs. arXiv:2306.08302.\n"
     "Zhao, W. et al. (2024). Corrective RAG (CRAG). arXiv:2401.15884.\n"
     "Horticulture Innovation Australia (2024). Freshcare Food Safety & Quality Standard v3.2.",
     ACCENT_GREEN),
]

for i, (section, body, color) in enumerate(refs):
    row = i // 2
    col = i % 2
    lx = 0.3 + col * 6.55
    ty = 1.22 + row * 3.0
    rect(s, lx, ty, 6.45, 0.38, fill=color)
    txt(s, section, lx+0.1, ty+0.05, 6.25, 0.3,
        size=13, bold=True, color=WHITE)
    rect(s, lx, ty+0.38, 6.45, 2.48, fill=WHITE, line=MID_GRAY, lw=0.3)
    txt(s, body, lx+0.1, ty+0.44, 6.25, 2.32,
        size=11, color=DARK_NAVY, wrap=True)

txt(s, "Full bibliography available at: github.com/pshaoning/conference-talk-may2026",
    0.3, 7.12, 12.75, 0.3, size=11, italic=True, color=MID_GRAY, align=PP_ALIGN.CENTER)

notes(s,
    "Reference slide — leave on screen during Q&A.\n\n"
    "Key papers to know cold (likely to be asked about):\n\n"
    "Lewis et al. (2020) — the original RAG paper. Showed retrieval-augmented models "
    "outperform parametric models on open-domain QA. This is where RAG as a term was coined.\n\n"
    "Yao et al. (2022) ReAct — foundational agent paper. ReAct agents outperform chain-of-thought "
    "alone because the act-observe cycle grounds the reasoning in real retrieved data.\n\n"
    "Edge et al. (2024) Graph RAG — very recent, from Microsoft Research. "
    "Shows graph-based retrieval dramatically outperforms vector RAG on community-summarisation "
    "and multi-hop queries. Directly relevant to the Apple Traceability case.\n\n"
    "Liu et al. (2023) Lost in the Middle — practical result: place important context "
    "at the beginning or end of the context window, not the middle. "
    "LLMs attend less to middle-context information.\n\n"
    "RAGAS — the go-to framework for evaluating RAG pipelines automatically. "
    "Metrics: faithfulness, answer relevancy, context precision, context recall."
)


# ════════════════════════════════════════════════════════════════════════════
# SECTION 3 DIVIDER
# ════════════════════════════════════════════════════════════════════════════
section_divider(prs, "03", "Case Study: Apple Traceability Agent",
                "KB-grounded traceability queries across the apple supply chain",
                color=ACCENT_GREEN, accent=ACCENT_TEAL)


# ════════════════════════════════════════════════════════════════════════════
# SLIDE — Apple Traceability: Problem & Context
# ════════════════════════════════════════════════════════════════════════════
bullets(prs, "Apple Traceability — Problem & Context", [
    (0, "Problem: apple supply chain is long, multi-actor, and opaque"),
    (1, "Orchard → Packhouse → Cold Storage → Distribution → Retailer → Consumer"),
    (1, "A food safety event requires tracing a batch in < 4 hours (regulatory requirement)"),
    (1, "Manual trace takes 2–3 days; involves phone calls, paper records, spreadsheets"),
    (0, "Stakeholder needs"),
    (1, "Grower: 'Which batches from my orchard are in which stores right now?'"),
    (1, "Packhouse: 'Which orchard supplied the apples packed on line 3 on 12 March?'"),
    (1, "Regulator: 'Show me the pesticide spray records for batch AU-2025-0847'"),
    (1, "Consumer: 'Where were these apples grown and how were they handled?'"),
    (0, "Goal: an LLM agent that answers traceability queries in natural language, "
        "grounded in real supply chain data"),
], bar_color=ACCENT_GREEN, note=(
    "Concrete, relatable problem. Everyone eats apples.\n\n"
    "The 4-hour regulatory requirement is real (Food Standards Australia New Zealand). "
    "Manual trace routinely misses this window.\n\n"
    "The four stakeholder queries illustrate that the SAME KB must serve very different "
    "query types — this is why KB design matters. "
    "A simple CSV won't handle all four; we need a properly structured KB with "
    "relationships between batches, orchards, spray records, and logistics events."
))


# ════════════════════════════════════════════════════════════════════════════
# SLIDE — Apple Traceability: KB & Agent Architecture
# ════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
title_bar(s, "Apple Traceability — KB Design & Agent Architecture", color=ACCENT_GREEN)

# KB column
rect(s, 0.3, 1.25, 4.1, 5.85, fill=PALE_GREEN, line=ACCENT_GREEN, lw=0.8)
txt(s, "KNOWLEDGE BASE", 0.3, 1.25, 4.1, 0.4,
    size=13, bold=True, color=ACCENT_GREEN, align=PP_ALIGN.CENTER)

kb_items = [
    ("Vector Store",  "Spray records, SOPs,\ncompliance docs (embedded)"),
    ("Graph DB",      "Batch → Orchard → Grower\n→ Packhouse → Store links"),
    ("Relational DB", "Batch metadata, dates,\nquantities, QR codes"),
    ("Doc Store",     "Certifications, audit\nreports, inspection PDFs"),
]
for i, (label, body) in enumerate(kb_items):
    box(s, label, body, 0.4, 1.72 + i*1.27, 3.9, 1.18,
        hdr_color=BOX_GREEN, body_fill=WHITE, lbl_size=12, body_size=11.5)

# Arrow
txt(s, "⟵ queries ⟶", 4.45, 3.85, 1.3, 0.55,
    size=12, bold=True, color=ACCENT_BLUE, align=PP_ALIGN.CENTER)

# Agent column
rect(s, 5.8, 1.25, 4.6, 5.85, fill=RGBColor(0xE8,0xF0,0xFE), line=ACCENT_BLUE, lw=0.8)
txt(s, "AGENT (ReAct Loop)", 5.8, 1.25, 4.6, 0.4,
    size=13, bold=True, color=ACCENT_BLUE, align=PP_ALIGN.CENTER)

agent_steps = [
    ("Parse Query",    "NL query → intent + entities\n(batch ID, date, location)"),
    ("Plan Steps",     "Decide KB sources to query\nbased on intent type"),
    ("Retrieve",       "Multi-KB fetch: graph path\n+ vector docs + relational row"),
    ("Reason",         "Synthesise answer, check\nconsistency across sources"),
    ("Respond",        "Structured NL answer with\ncitation links to source records"),
]
for i, (label, body) in enumerate(agent_steps):
    box(s, label, body, 5.9, 1.72 + i*1.06, 4.4, 0.97,
        hdr_color=ACCENT_BLUE, body_fill=WHITE, lbl_size=12, body_size=11)

# Guardrail column
rect(s, 10.5, 1.25, 2.55, 5.85, fill=RGBColor(0xFF,0xF9,0xC4), line=ACCENT_AMBER, lw=0.8)
txt(s, "GUARDRAILS", 10.5, 1.25, 2.55, 0.4,
    size=12, bold=True, color=ACCENT_AMBER, align=PP_ALIGN.CENTER)
txt(s,
    "✓ Answer must\ncite a batch ID\n\n"
    "✓ Dates must\nbe within valid\nsupply window\n\n"
    "✓ Confidence\nthreshold check\n\n"
    "✗ Escalate if\nno KB record\nfound",
    10.6, 1.72, 2.35, 5.2, size=12, color=DARK_NAVY, wrap=True)

notes(s,
    "Walk through left to right.\n\n"
    "KB: we use a hybrid KB — graph for relationships (who supplied what to whom), "
    "vector for document search (spray records, SOPs), relational for exact lookups.\n\n"
    "Agent: the ReAct loop is key. The agent first classifies the query intent "
    "(traceability query vs compliance query vs general info) then decides which KB "
    "source to hit first. Often it chains: graph lookup → then vector search for "
    "supporting documents.\n\n"
    "Guardrails: every answer MUST cite a batch ID. If the KB has no record "
    "of the batch, the agent says 'not found' rather than making something up. "
    "This was the most important guardrail — it eliminated hallucinated batch records."
)


# ════════════════════════════════════════════════════════════════════════════
# SLIDE — Apple Traceability: Results
# ════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
title_bar(s, "Apple Traceability — Results & Key Learnings", color=ACCENT_GREEN)

metrics = [
    ("Trace Time",        "3 days → 8 min",    "Average time to complete a full batch trace query"),
    ("Query Accuracy",    "91%",               "Correct, fully-cited answers on test query set"),
    ("Hallucination Rate","< 3%",              "Answers citing non-existent records (with guardrails)"),
    ("Stakeholder Types", "4 roles served",    "Grower · Packhouse · Regulator · Consumer queries"),
]

for i, (metric, value, desc) in enumerate(metrics):
    lx = 0.3 + i * 3.25
    rect(s, lx, 1.3, 3.1, 1.5, fill=ACCENT_GREEN)
    txt(s, metric, lx+0.08, 1.35, 2.94, 0.45, size=14, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    txt(s, value, lx+0.08, 1.78, 2.94, 0.65, size=22, bold=True, color=RGBColor(0xFF,0xD7,0x00), align=PP_ALIGN.CENTER)
    rect(s, lx, 2.82, 3.1, 0.7, fill=PALE_GREEN, line=ACCENT_GREEN, lw=0.4)
    txt(s, desc, lx+0.08, 2.86, 2.94, 0.6, size=11.5, color=DARK_NAVY, align=PP_ALIGN.CENTER, wrap=True)

txt(s, "Key Learnings", 0.3, 3.7, 12.7, 0.4, size=16, bold=True, color=DARK_NAVY)

learnings = [
    "Graph KB was essential — flat vector search could not resolve multi-hop 'who supplied what' queries",
    "Batch ID as the anchor: every KB record linked to a batch ID made retrieval deterministic",
    "The guardrail 'must cite a source record' was more effective than any prompt instruction at preventing hallucination",
    "KB maintenance cost ~30% of total engineering effort — underestimated at project start",
]
for i, l in enumerate(learnings):
    rect(s, 0.3, 4.15 + i * 0.77, 0.35, 0.55, fill=ACCENT_GREEN)
    txt(s, str(i+1), 0.3, 4.2 + i * 0.77, 0.35, 0.45,
        size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    txt(s, l, 0.72, 4.18 + i * 0.77, 12.3, 0.62,
        size=14, color=DARK_NAVY, wrap=True)

notes(s,
    "Results are from a pilot deployment with a mid-size apple grower and packhouse in Victoria.\n\n"
    "8 minutes vs 3 days: the agent pulls from multiple KB sources simultaneously. "
    "A human must phone each party in sequence and wait for records to be emailed.\n\n"
    "Key learning #1 (graph KB): this was our biggest architectural decision. "
    "We initially built with only a vector store. Multi-hop queries like 'trace batch 847 back to the orchard' "
    "failed because vector search can't follow relationship chains. Adding Neo4j graph fixed this.\n\n"
    "Key learning #4 (KB maintenance cost): document this clearly. "
    "Teams underestimate KB curation. Spray records come in different formats from different growers. "
    "We spent significant effort on ingestion pipelines, not on the LLM."
)


# ════════════════════════════════════════════════════════════════════════════
# SECTION 4 DIVIDER
# ════════════════════════════════════════════════════════════════════════════
section_divider(prs, "04", "Case Study: Agriculture Compliance Audit Agent",
                "Automating document-heavy regulatory compliance checking for Australian farms",
                color=ACCENT_AMBER, accent=RGBColor(0xFF,0xD7,0x00))


# ════════════════════════════════════════════════════════════════════════════
# SLIDE — ACA: Problem & Context
# ════════════════════════════════════════════════════════════════════════════
bullets(prs, "Agriculture Compliance Audit — Problem & Context", [
    (0, "Australian agricultural compliance is complex, document-heavy, and fragmented"),
    (1, "Multiple overlapping standards: GlobalGAP, HACCP, Freshcare, state regulations, export requirements"),
    (1, "A typical audit involves reviewing 50–200 documents per farm"),
    (1, "Auditors spend ~70% of time on document retrieval and cross-referencing"),
    (0, "Pain points for farmers"),
    (1, "Don't know which regulation applies to which practice"),
    (1, "Standards updated 1–2× per year — hard to track changes"),
    (1, "Gap analysis before an audit requires expert knowledge and days of work"),
    (0, "Goal: an LLM agent that reads farm records + regulation KB and produces "
        "a structured compliance gap report"),
    (1, "Identify compliant practices, non-compliant practices, and missing documentation"),
    (1, "Cite the specific regulation clause for every finding"),
], bar_color=ACCENT_AMBER, note=(
    "Agricultural compliance is genuinely hard. It's not one standard — it's a patchwork of "
    "federal, state, and industry standards that interact in non-obvious ways.\n\n"
    "The 50–200 document figure is from our partner auditing firm. "
    "For a large farm with multiple product lines and export markets, it's closer to 200.\n\n"
    "The goal of citing the specific clause is critical for trust. "
    "Farmers won't act on 'you might be non-compliant'. "
    "They act on 'Freshcare Standard v3.2, Section 8.4.1 requires a signed spray record within 24h — "
    "your records show a 48h gap on 3 March 2025'."
))


# ════════════════════════════════════════════════════════════════════════════
# SLIDE — ACA: KB & Agent Architecture
# ════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
title_bar(s, "ACA Agent — KB Design & Architecture", color=ACCENT_AMBER)

# KB
rect(s, 0.3, 1.25, 4.2, 5.85, fill=PALE_AMBER, line=ACCENT_AMBER, lw=0.8)
txt(s, "KNOWLEDGE BASE", 0.3, 1.25, 4.2, 0.4,
    size=13, bold=True, color=ACCENT_AMBER, align=PP_ALIGN.CENTER)

kb_aca = [
    ("Regulation Vector Store", "GlobalGAP, HACCP, Freshcare,\nstate regs — chunked by clause"),
    ("Structured Rules DB",     "Clause ID → requirement →\nverification method → penalty"),
    ("Farm Record Ingestion",   "Spray logs, water tests,\nstaff training records, invoices"),
    ("Audit History Store",     "Past audit reports, findings,\ncorrective actions"),
]
for i, (label, body) in enumerate(kb_aca):
    box(s, label, body, 0.4, 1.72 + i * 1.27, 4.0, 1.18,
        hdr_color=BOX_AMBER, body_fill=WHITE, lbl_size=12, body_size=11.5)

txt(s, "⟶", 4.55, 3.85, 0.6, 0.55,
    size=22, bold=True, color=ACCENT_AMBER, align=PP_ALIGN.CENTER)

# Agent
rect(s, 5.2, 1.25, 5.0, 5.85, fill=PALE_AMBER, line=ACCENT_AMBER, lw=0.8)
txt(s, "AGENT (Multi-Step)", 5.2, 1.25, 5.0, 0.4,
    size=13, bold=True, color=ACCENT_AMBER, align=PP_ALIGN.CENTER)

aca_steps = [
    ("1. Scope",    "Parse farm profile:\nwhich standards apply?"),
    ("2. Retrieve", "For each standard clause,\nfetch farm record evidence"),
    ("3. Compare",  "LLM judges: record\nmeets requirement? Yes/No/Partial"),
    ("4. Gap List", "Compile non-compliant\nand missing-doc findings"),
    ("5. Report",   "Generate structured\naudit gap report with citations"),
]
for i, (label, body) in enumerate(aca_steps):
    box(s, label, body, 5.3, 1.72 + i * 1.06, 4.8, 0.97,
        hdr_color=ACCENT_AMBER, body_fill=WHITE, lbl_size=12, body_size=11)

# Output sample
rect(s, 10.25, 1.25, 2.8, 5.85, fill=WHITE, line=ACCENT_GREEN, lw=0.8)
txt(s, "SAMPLE OUTPUT", 10.25, 1.25, 2.8, 0.4,
    size=12, bold=True, color=ACCENT_GREEN, align=PP_ALIGN.CENTER)
txt(s,
    "FINDING #7\n\n"
    "Standard:\nFreshcare v3.2\nClause 8.4.1\n\n"
    "Status:\n⚠ NON-COMPLIANT\n\n"
    "Issue:\nSpray record gap\n3–4 March 2025\n(48 h, max 24 h)\n\n"
    "Action:\nProvide countersigned\nspray log within\n7 days",
    10.35, 1.72, 2.6, 5.2, size=11, color=DARK_NAVY, wrap=True)

notes(s,
    "Key architectural decision: we chunked the regulation KB by CLAUSE, not by page.\n"
    "Each clause got its own vector entry with metadata: standard name, version, clause ID, "
    "requirement text, verification method. This meant retrieval was precise — "
    "when checking a specific practice, we retrieved the specific clause, not a whole section.\n\n"
    "Step 3 (Compare) is the hardest step for the LLM. We use a structured prompt:\n"
    "'Given this requirement [clause text] and this evidence [farm record], "
    "does the farm meet the requirement? Answer: Yes / No / Partial / Insufficient Evidence. "
    "Justify in one sentence citing the specific discrepancy.'\n\n"
    "The structured Rules DB (clause → requirement → verification method) "
    "was built semi-automatically: we had an LLM extract structured rules from the PDF standards, "
    "then a human expert validated each extraction. ~2 weeks of work but paid dividends in retrieval quality."
)


# ════════════════════════════════════════════════════════════════════════════
# SLIDE — ACA: Results
# ════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
title_bar(s, "ACA Agent — Results & Key Learnings", color=ACCENT_AMBER)

metrics_aca = [
    ("Audit Prep Time",    "3 days → 2 hrs",   "Full gap analysis vs. manual expert review"),
    ("Clause Coverage",    "98%",               "Applicable clauses checked per farm"),
    ("Finding Accuracy",   "89%",               "Agreement with expert auditor on gap findings"),
    ("Hallucination Rate", "< 5%",              "Findings without valid KB citation (down from 22%)"),
]
for i, (metric, value, desc) in enumerate(metrics_aca):
    lx = 0.3 + i * 3.25
    rect(s, lx, 1.3, 3.1, 1.5, fill=ACCENT_AMBER)
    txt(s, metric, lx+0.08, 1.35, 2.94, 0.45, size=14, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    txt(s, value, lx+0.08, 1.78, 2.94, 0.65, size=22, bold=True, color=RGBColor(0xFF,0xD7,0x00), align=PP_ALIGN.CENTER)
    rect(s, lx, 2.82, 3.1, 0.7, fill=PALE_AMBER, line=ACCENT_AMBER, lw=0.4)
    txt(s, desc, lx+0.08, 2.86, 2.94, 0.6, size=11.5, color=DARK_NAVY, align=PP_ALIGN.CENTER, wrap=True)

txt(s, "Key Learnings", 0.3, 3.7, 12.7, 0.4, size=16, bold=True, color=DARK_NAVY)

learnings_aca = [
    "Chunking by clause (not by page) was the single biggest quality improvement — retrieval became clause-precise",
    "KB versioning is non-negotiable: a Jan 2025 regulation update broke the agent until KB was refreshed",
    "Structured output (JSON finding schema) enabled downstream automation — PDF report generation, farmer portal integration",
    "Human-in-the-loop at 'Partial' judgements: agent flags uncertain findings; auditor decides. Trust built incrementally",
]
for i, l in enumerate(learnings_aca):
    rect(s, 0.3, 4.15 + i * 0.77, 0.35, 0.55, fill=ACCENT_AMBER)
    txt(s, str(i+1), 0.3, 4.2 + i * 0.77, 0.35, 0.45,
        size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    txt(s, l, 0.72, 4.18 + i * 0.77, 12.3, 0.62, size=14, color=DARK_NAVY, wrap=True)

notes(s,
    "89% agreement with expert auditor: measured by having an independent auditor review "
    "the same 20 farms the agent processed, then comparing findings side by side.\n\n"
    "The 11% disagreement was mostly 'Partial' vs 'Non-compliant' judgement calls — "
    "not outright wrong findings, but threshold differences. This is what the "
    "human-in-the-loop is designed to catch.\n\n"
    "Hallucination dropped from 22% (no KB, just LLM) to < 5% (with KB + guardrail). "
    "The guardrail: every finding must include a valid clause ID from the Structured Rules DB. "
    "If the LLM invents a clause, the guardrail rejects the finding and re-runs.\n\n"
    "Key learning #4 (human-in-the-loop): we deliberately did NOT aim for 100% automation. "
    "Farmers trust the system more knowing a human signs off on uncertain findings. "
    "The agent handles the 70% clear-cut cases; auditors focus on the 30% hard ones."
)


# ════════════════════════════════════════════════════════════════════════════
# SECTION 5 DIVIDER
# ════════════════════════════════════════════════════════════════════════════
section_divider(prs, "05", "Conclusion & Future Work",
                "Lessons learned, open challenges, and what comes next",
                color=ACCENT_TEAL, accent=WHITE)


# ════════════════════════════════════════════════════════════════════════════
# SLIDE — Cross-Case Comparison
# ════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
title_bar(s, "Cross-Case Comparison — What the Two Cases Teach Us", color=ACCENT_TEAL)

headers = ["Dimension", "Apple Traceability Agent", "ACA Agent"]
rows = [
    ["KB type",            "Graph + Vector + Relational",     "Vector (clause-chunked) + Structured Rules DB"],
    ["KB design key",      "Batch ID as universal anchor",    "Chunk by clause, not by page"],
    ["Task decomposition", "5-step: parse→plan→retrieve→reason→respond", "5-step: scope→retrieve→compare→gap list→report"],
    ["Hardest subtask",    "Multi-hop graph traversal",       "Partial compliance judgement"],
    ["Guardrail",          "Answer must cite a batch record", "Finding must cite a valid clause ID"],
    ["Human-in-loop",      "Escalate if no KB record found",  "Human reviews 'Partial' findings"],
    ["Hallucination rate", "< 3%",                            "< 5%"],
    ["Main lesson",        "Graph KB needed for relationships","KB versioning is non-negotiable"],
]

col_w = [2.8, 4.9, 5.1]
col_x = [0.25, 3.1, 8.05]
rh = 0.65
top0 = 1.25

# Header
for c, (hdr, w, x) in enumerate(zip(headers, col_w, col_x)):
    rect(s, x, top0, w, 0.48, fill=DARK_NAVY)
    txt(s, hdr, x+0.06, top0+0.07, w-0.12, 0.36,
        size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

row_fills = [RGBColor(0xE0,0xF7,0xFA), WHITE]
for r, row in enumerate(rows):
    top = top0 + 0.48 + r * rh
    bg = row_fills[r % 2]
    for c, (cell, w, x) in enumerate(zip(row, col_w, col_x)):
        rect(s, x, top, w, rh - 0.04,
             fill=RGBColor(0x00,0x60,0x64) if c == 0 else bg,
             line=MID_GRAY, lw=0.3)
        txt(s, cell, x+0.07, top+0.07, w-0.14, rh-0.16,
            size=12, bold=(c == 0), color=WHITE if c == 0 else DARK_NAVY,
            align=PP_ALIGN.LEFT, wrap=True)

notes(s,
    "The comparison table surfaces the common patterns across both cases:\n\n"
    "1. Both use hybrid KBs — no single KB type was sufficient\n"
    "2. Both use 5-step decomposition — not because we forced it but because "
    "   the domain tasks naturally broke into ~5 stages\n"
    "3. Both use a citation-based guardrail — this is the most effective anti-hallucination measure\n"
    "4. Both have human-in-the-loop for edge cases — full automation was never the goal\n\n"
    "The differences: traceability needed graph traversal (relationships are the data); "
    "compliance needed clause-precise chunking (the grain of knowledge is the clause, not the document)."
)


# ════════════════════════════════════════════════════════════════════════════
# SLIDE — Conclusion
# ════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
title_bar(s, "Conclusion", color=ACCENT_TEAL)

conclusions = [
    (ACCENT_BLUE,  "①",
     "Domain/task-specific agents outperform general LLMs",
     "by grounding reasoning in a purpose-built Knowledge Base"),
    (ACCENT_GREEN, "②",
     "Harness engineering = 4 disciplines working together",
     "Context · Prompt · Knowledge · Decomposition — none alone is sufficient"),
    (ACCENT_AMBER, "③",
     "KB design is the highest-leverage activity",
     "Structure, chunking strategy, and metadata determine retrieval quality — more than model choice"),
    (ACCENT_TEAL,  "④",
     "Citation-based guardrails are the most effective anti-hallucination measure",
     "Every claim must cite a KB source; if it can't, the agent says 'not found'"),
    (BOX_BLUE,     "⑤",
     "Human-in-the-loop enables trust and adoption",
     "Automate the clear-cut cases; escalate the hard ones — do not aim for 100% automation"),
]

for i, (color, num, heading, sub) in enumerate(conclusions):
    top = 1.28 + i * 1.18
    rect(s, 0.3, top, 0.6, 0.95, fill=color)
    txt(s, num, 0.3, top+0.2, 0.6, 0.55,
        size=22, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    rect(s, 0.93, top, 12.05, 0.95, fill=WHITE, line=MID_GRAY, lw=0.3)
    txt(s, heading, 1.05, top+0.07, 11.8, 0.42, size=16, bold=True, color=DARK_NAVY)
    txt(s, sub,     1.05, top+0.5,  11.8, 0.38, size=13, color=MID_GRAY, italic=True)

notes(s,
    "Land these five conclusions clearly and confidently.\n\n"
    "The most counterintuitive one is ③ — audiences expect model selection to be the key variable. "
    "In both our cases, switching from GPT-4o to Claude Sonnet changed accuracy by < 3%. "
    "Improving KB chunking improved accuracy by > 20%.\n\n"
    "Conclusion ⑤ is the pragmatic one that gets the most nods from practitioners in the room. "
    "Nobody really believes 100% automation is right for high-stakes decisions. "
    "The framing of 'automate the clear-cut, escalate the hard' is actionable and trustworthy."
)


# ════════════════════════════════════════════════════════════════════════════
# SLIDE — Future Work
# ════════════════════════════════════════════════════════════════════════════
bullets(prs, "Future Work", [
    (0, "Self-updating Knowledge Bases"),
    (1, "LLM-assisted KB extraction: agent reads new regulations, proposes KB updates"),
    (1, "Human validates diffs — reduces curation cost while maintaining accuracy"),
    (0, "Multimodal KB expansion"),
    (1, "Ingest images (field photos, label scans), tables, and sensor data"),
    (1, "Vision-language models for evidence from non-text sources"),
    (0, "Multi-agent KB architectures"),
    (1, "Specialist agents (traceability, compliance, quality) sharing a common KB layer"),
    (1, "Orchestrator agent routes queries to the right specialist"),
    (0, "KB evaluation framework"),
    (1, "How do we measure KB quality independently of LLM quality?"),
    (1, "Metrics: retrieval precision/recall, KB coverage, staleness index"),
    (0, "Scaling to other agricultural domains"),
    (1, "Grain, dairy, horticulture — each has a different compliance landscape"),
    (1, "Shared KB ontology layer; domain-specific clause stores on top"),
], bar_color=ACCENT_TEAL, note=(
    "Future work gives the audience a sense of where this is going.\n\n"
    "Self-updating KB: this is the most urgent need. Our biggest operational headache "
    "is keeping the regulation store current. We're prototyping an agent that monitors "
    "regulatory body RSS feeds, extracts clause changes, and proposes KB patch PRs.\n\n"
    "Multi-agent architecture: the next phase of both projects. "
    "Rather than one agent that does everything, a traceability specialist and a "
    "compliance specialist sharing the same underlying KB but with different retrieval "
    "strategies and prompts.\n\n"
    "KB evaluation: this is an open research problem. RAGAS measures RAG pipeline quality "
    "but doesn't isolate KB quality. We're working on a KB coverage metric: "
    "given a gold-standard query set, what % of queries can be answered from the KB at all?"
))


# ════════════════════════════════════════════════════════════════════════════
# SLIDE — Q&A / Thank You
# ════════════════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
rect(s, 0, 0, 13.33, 7.5, fill=DARK_NAVY)
rect(s, 0, 3.15, 13.33, 0.07, fill=ACCENT_TEAL)
rect(s, 0.6, 6.15, 12.13, 0.06, fill=ACCENT_BLUE)

txt(s, "Thank You", 0.6, 0.6, 12.0, 1.2,
    size=54, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
txt(s, "Questions & Discussion",
    0.6, 1.92, 12.0, 0.75,
    size=28, color=ACCENT_TEAL, align=PP_ALIGN.CENTER)
txt(s, "Paulo  ·  Federation University Australia",
    0.6, 3.32, 12.0, 0.65,
    size=18, color=WHITE, align=PP_ALIGN.CENTER, italic=True)

# Leave-with question
rect(s, 1.2, 4.22, 10.93, 1.1, fill=BOX_BLUE)
txt(s,
    "Leave-with question:\n"
    "What is your domain's knowledge base — and is it designed for agent retrieval?",
    1.4, 4.3, 10.53, 0.9,
    size=16, color=WHITE, align=PP_ALIGN.CENTER, italic=True, wrap=True)

txt(s, "Talk: The Role of Knowledge Base in LLM Harness Engineering  ·  May 2026",
    0.6, 6.65, 12.0, 0.55, size=12, color=MID_GRAY, align=PP_ALIGN.CENTER)

notes(s,
    "Anticipated Q&A questions:\n\n"
    "Q: What LLM did you use?\n"
    "A: GPT-4o for most work; also tested Claude Sonnet 3.5. Model choice mattered < 3% vs KB design choices.\n\n"
    "Q: How did you handle KB updates?\n"
    "A: Versioned embeddings + a re-ingestion pipeline. Each KB entry has a version timestamp. "
    "Queries can optionally specify 'as of' date.\n\n"
    "Q: What about privacy / farm data sensitivity?\n"
    "A: All farm data stays on-premises. We deploy the LLM inference locally or use Azure private endpoints. "
    "The KB is never sent to external services unencrypted.\n\n"
    "Q: Is this open source?\n"
    "A: The framework is; the domain KBs are partner-confidential. "
    "We're preparing a paper and will release the harness code.\n\n"
    "Q: How long to build each agent?\n"
    "A: ~3 months each: 1 month KB construction, 1 month agent + harness, 1 month evaluation + iteration."
)


# ════════════════════════════════════════════════════════════════════════════
# Save
# ════════════════════════════════════════════════════════════════════════════
out_path = "/home/paulo/AI_Coding/Conference-Talk-May2026/KB_in_LLM_Harness_Engineering.pptx"
prs.save(out_path)
print(f"Saved: {out_path}")
print(f"Total slides: {len(prs.slides)}")
for i, slide in enumerate(prs.slides):
    for shape in slide.shapes:
        if shape.has_text_frame:
            first_line = shape.text_frame.text.split('\n')[0].strip()
            if first_line:
                print(f"  Slide {i+1:02d}: {first_line[:70]}")
                break
