"""
Build PPT: The Role of Knowledge Base in LLM Harness Engineering
Conference Invited Talk - May 2026
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
import copy

# ── Colour palette ──────────────────────────────────────────────────────────
DARK_NAVY   = RGBColor(0x0D, 0x1B, 0x2A)   # slide background / title text
ACCENT_BLUE = RGBColor(0x1E, 0x90, 0xFF)   # headings, dividers
LIGHT_GRAY  = RGBColor(0xF2, 0xF4, 0xF8)   # body background
WHITE       = RGBColor(0xFF, 0xFF, 0xFF)
MID_GRAY    = RGBColor(0x55, 0x65, 0x77)

prs = Presentation()
prs.slide_width  = Inches(13.33)
prs.slide_height = Inches(7.5)

BLANK = prs.slide_layouts[6]   # completely blank


# ── Helper functions ─────────────────────────────────────────────────────────

def add_rect(slide, left, top, width, height, fill_color=None, line_color=None, line_width=None):
    shape = slide.shapes.add_shape(1, Inches(left), Inches(top), Inches(width), Inches(height))
    shape.line.fill.background()
    if fill_color:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_color
    else:
        shape.fill.background()
    if line_color:
        shape.line.color.rgb = line_color
        shape.line.width = Pt(line_width or 1)
    else:
        shape.line.fill.background()
    return shape


def add_text(slide, text, left, top, width, height,
             font_size=18, bold=False, color=WHITE, align=PP_ALIGN.LEFT,
             italic=False, wrap=True):
    txBox = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    txBox.word_wrap = wrap
    tf = txBox.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    return txBox


def add_bullet_slide(prs, title_text, bullets):
    """Generic content slide with title bar and bullet list."""
    slide = prs.slides.add_slide(BLANK)

    # Background
    add_rect(slide, 0, 0, 13.33, 7.5, fill_color=LIGHT_GRAY)

    # Title bar
    add_rect(slide, 0, 0, 13.33, 1.1, fill_color=DARK_NAVY)
    add_text(slide, title_text, 0.3, 0.15, 12.5, 0.85,
             font_size=28, bold=True, color=WHITE, align=PP_ALIGN.LEFT)

    # Accent line
    add_rect(slide, 0, 1.1, 13.33, 0.05, fill_color=ACCENT_BLUE)

    # Bullets
    txBox = slide.shapes.add_textbox(Inches(0.5), Inches(1.4), Inches(12.3), Inches(5.8))
    txBox.word_wrap = True
    tf = txBox.text_frame
    tf.word_wrap = True

    for i, (level, text) in enumerate(bullets):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.level = level
        p.space_before = Pt(6 if level == 0 else 2)
        run = p.add_run()
        run.text = ("• " if level == 0 else "  ‒ ") + text
        run.font.size = Pt(20 if level == 0 else 17)
        run.font.bold = (level == 0)
        run.font.color.rgb = DARK_NAVY if level == 0 else MID_GRAY

    return slide


# ── Slide 1 — Title ──────────────────────────────────────────────────────────
slide1 = prs.slides.add_slide(BLANK)
add_rect(slide1, 0, 0, 13.33, 7.5, fill_color=DARK_NAVY)
add_rect(slide1, 0, 2.9, 13.33, 0.08, fill_color=ACCENT_BLUE)

add_text(slide1,
         "The Role of Knowledge Base\nin LLM Harness Engineering",
         0.6, 0.8, 12.0, 2.2,
         font_size=40, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

add_text(slide1,
         "Invited Talk  ·  Conference  ·  May 2026",
         0.6, 3.1, 12.0, 0.6,
         font_size=20, color=ACCENT_BLUE, align=PP_ALIGN.CENTER)

add_text(slide1,
         "Paulo\nFederation University Australia",
         0.6, 3.9, 12.0, 1.2,
         font_size=18, color=WHITE, align=PP_ALIGN.CENTER, italic=True)

add_text(slide1,
         "AI · NLP · Knowledge Engineering",
         0.6, 6.6, 12.0, 0.6,
         font_size=13, color=MID_GRAY, align=PP_ALIGN.CENTER)


# ── Slide 2 — Agenda ─────────────────────────────────────────────────────────
add_bullet_slide(prs, "Agenda", [
    (0, "1.  Setting the scene — Why LLMs alone are not enough"),
    (0, "2.  LLM Harness Engineering — What it is and why it matters"),
    (0, "3.  Knowledge Bases in the LLM ecosystem"),
    (0, "4.  Architectural patterns — Connecting KB to LLM harnesses"),
    (0, "5.  Real-world case studies"),
    (0, "6.  Challenges, open problems & future directions"),
    (0, "7.  Takeaways & Q&A"),
])


# ── Slide 3 — Why LLMs Alone Are Not Enough ──────────────────────────────────
add_bullet_slide(prs, "1. Why LLMs Alone Are Not Enough", [
    (0, "LLMs are powerful general reasoners — but they have inherent limits"),
    (1, "Knowledge cutoff: training data has a fixed date"),
    (1, "Hallucination: confident but incorrect answers"),
    (1, "No access to private/domain-specific knowledge"),
    (1, "High cost to retrain or fine-tune for every update"),
    (0, "The gap between 'knowing language' and 'knowing facts'"),
    (1, "Language models ≠ knowledge stores"),
    (1, "Parametric knowledge is frozen at training time"),
    (0, "Enterprise and academic use cases demand accuracy + freshness"),
    (1, "Healthcare, law, finance, education cannot tolerate hallucination"),
])


# ── Slide 4 — LLM Harness Engineering ────────────────────────────────────────
add_bullet_slide(prs, "2. LLM Harness Engineering", [
    (0, "Definition: the discipline of orchestrating LLMs within a controlled system"),
    (1, "Tools, prompts, memory, agents, guardrails — working in concert"),
    (1, "The 'harness' constrains, guides, and augments the LLM"),
    (0, "Key components of a harness"),
    (1, "Prompt engineering & templates"),
    (1, "Tool/function calling (code execution, APIs, search)"),
    (1, "Memory systems (short-term, episodic, semantic)"),
    (1, "Agents & multi-agent orchestration"),
    (1, "Knowledge Base integration ← today's focus"),
    (0, "Goal: reliable, auditable, domain-accurate AI systems"),
])


# ── Slide 5 — Knowledge Bases in LLM Ecosystem ───────────────────────────────
add_bullet_slide(prs, "3. Knowledge Bases in the LLM Ecosystem", [
    (0, "What is a Knowledge Base (KB) in this context?"),
    (1, "Structured or unstructured corpus of domain facts, documents, rules"),
    (1, "Can be static (docs) or dynamic (live DB, APIs)"),
    (0, "Types of KBs used with LLMs"),
    (1, "Vector stores — dense semantic retrieval (FAISS, Chroma, Pinecone, Weaviate)"),
    (1, "Graph KBs — entity-relationship reasoning (Neo4j, Amazon Neptune)"),
    (1, "Relational DBs — structured fact lookup via Text-to-SQL"),
    (1, "Document stores — full-text + metadata search (Elasticsearch, OpenSearch)"),
    (1, "Ontologies & taxonomies — formal concept hierarchies (OWL, RDF)"),
    (0, "KB ≠ just a database — it must support reasoning-friendly retrieval"),
])


# ── Slide 6 — Architectural Patterns ─────────────────────────────────────────
add_bullet_slide(prs, "4. Architectural Patterns — KB ↔ LLM Harness", [
    (0, "Pattern 1: Retrieval-Augmented Generation (RAG)"),
    (1, "Query → retrieve relevant chunks → inject into prompt → generate"),
    (1, "Variants: naive RAG, advanced RAG, modular RAG, graph RAG"),
    (0, "Pattern 2: Tool-Augmented KB Lookup"),
    (1, "LLM calls KB as a tool/function call; result feeds next reasoning step"),
    (0, "Pattern 3: Agent-Mediated KB Access"),
    (1, "Multi-step agents plan, retrieve, validate, and synthesise from KB"),
    (0, "Pattern 4: KB-Grounded Prompt Templates"),
    (1, "Static context injection — curated facts baked into system prompt"),
    (0, "Choosing the right pattern depends on latency, accuracy, and cost trade-offs"),
])


# ── Slide 7 — Case Studies ────────────────────────────────────────────────────
add_bullet_slide(prs, "5. Real-World Case Studies", [
    (0, "Case 1 — AI Teaching Assistant (Federation University)"),
    (1, "KB: course materials, rubrics, past exams as vector store"),
    (1, "Harness: RAG + rubric-grounded marking agent"),
    (1, "Outcome: consistent, explainable automated feedback"),
    (0, "Case 2 — Clinical Decision Support"),
    (1, "KB: medical ontology + curated clinical guidelines"),
    (1, "Harness: tool-calling LLM + hallucination guardrails"),
    (0, "Case 3 — Legal Document Analysis"),
    (1, "KB: legislation corpus + case law graph"),
    (1, "Harness: graph RAG + citation verification agent"),
    (0, "Common lesson: KB design is often harder than LLM selection"),
])


# ── Slide 8 — Challenges & Future ────────────────────────────────────────────
add_bullet_slide(prs, "6. Challenges, Open Problems & Future Directions", [
    (0, "KB construction & maintenance"),
    (1, "Keeping KB current without manual curation overhead"),
    (1, "Handling conflicting, incomplete, or uncertain knowledge"),
    (0, "Retrieval quality"),
    (1, "Semantic gap between query and document representation"),
    (1, "Chunk size, overlap, and embedding model choice matter enormously"),
    (0, "Faithfulness & grounding"),
    (1, "LLM may ignore retrieved context and revert to parametric memory"),
    (0, "Future directions"),
    (1, "Self-updating KBs — LLM-assisted knowledge extraction & validation"),
    (1, "Multimodal KBs — images, tables, code, audio"),
    (1, "KB-native agents that reason over knowledge graphs natively"),
])


# ── Slide 9 — Takeaways ───────────────────────────────────────────────────────
add_bullet_slide(prs, "7. Takeaways", [
    (0, "LLM harness engineering is a systems discipline — not just prompting"),
    (0, "The Knowledge Base is the memory layer that makes LLMs trustworthy"),
    (0, "KB design (type, structure, retrieval strategy) shapes answer quality more than model choice"),
    (0, "RAG is the dominant pattern today — but graph RAG and agentic KB access are rising"),
    (0, "Domain-specific KBs unlock domain-specific reliability"),
    (0, "Open challenge: keeping KBs fresh, consistent, and reasoning-friendly"),
])


# ── Slide 10 — Q&A / Thank You ───────────────────────────────────────────────
slide10 = prs.slides.add_slide(BLANK)
add_rect(slide10, 0, 0, 13.33, 7.5, fill_color=DARK_NAVY)
add_rect(slide10, 0, 3.4, 13.33, 0.08, fill_color=ACCENT_BLUE)

add_text(slide10, "Thank You", 0.6, 0.9, 12.0, 1.2,
         font_size=52, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

add_text(slide10, "Questions & Discussion",
         0.6, 2.2, 12.0, 0.8,
         font_size=26, color=ACCENT_BLUE, align=PP_ALIGN.CENTER)

add_text(slide10,
         "Paulo  ·  Federation University Australia",
         0.6, 3.7, 12.0, 0.7,
         font_size=18, color=WHITE, align=PP_ALIGN.CENTER, italic=True)

add_text(slide10,
         "Topic: The Role of Knowledge Base in LLM Harness Engineering",
         0.6, 6.5, 12.0, 0.6,
         font_size=13, color=MID_GRAY, align=PP_ALIGN.CENTER)


# ── Save ──────────────────────────────────────────────────────────────────────
out_path = "/home/paulo/AI_Coding/Conference-Talk-May2026/KB_in_LLM_Harness_Engineering.pptx"
prs.save(out_path)
print(f"Saved: {out_path}")
print(f"Slides: {len(prs.slides)}")
