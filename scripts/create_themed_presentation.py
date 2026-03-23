"""
Generate a PowerPoint presentation summarizing Copilot Studio Agent Academy,
styled with the AIWorkshopTheme (Data & AI Day - Light) color scheme.
After generating, inject the actual theme XML from AIWorkshopTheme.thmx.
"""

import zipfile, os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE

# ── Theme color palette (from AIWorkshopTheme.thmx -> theme1.xml) ──
DK1       = RGBColor(0x08, 0x08, 0x08)
LT1       = RGBColor(0xFF, 0xFF, 0xFF)
DK2       = RGBColor(0x24, 0x3A, 0x5E)
LT2       = RGBColor(0xE6, 0xE6, 0xE6)
ACCENT1   = RGBColor(0x00, 0x78, 0xD4)
ACCENT2   = RGBColor(0x2A, 0x44, 0x6F)
ACCENT3   = RGBColor(0xC0, 0x3B, 0xC4)
ACCENT4   = RGBColor(0xFF, 0xB9, 0x00)
ACCENT5   = RGBColor(0xFF, 0x93, 0x49)
ACCENT6   = RGBColor(0x9B, 0xF0, 0x0B)

WHITE      = LT1
BG_WHITE   = LT1
TEXT_DARK  = DK1
TEXT_MED   = RGBColor(0x4A, 0x4A, 0x4A)
TEXT_LIGHT = RGBColor(0x6E, 0x6E, 0x6E)
CARD_BG    = RGBColor(0xF5, 0xF5, 0xF5)
HEADING_FONT = "Segoe UI Semibold"
BODY_FONT    = "Segoe UI"

prs = Presentation()
prs.slide_width  = Inches(13.333)
prs.slide_height = Inches(7.5)


def set_slide_bg(slide, color):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color

def add_rect(slide, left, top, width, height, fill_color, corner_radius=None):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    shape.line.fill.background()
    if corner_radius is not None:
        shape.adjustments[0] = corner_radius
    return shape

def hbar(slide, left, top, width, height, color):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    return shape

def tb(slide, left, top, width, height, text, size=18,
       color=TEXT_DARK, bold=False, align=PP_ALIGN.LEFT, font=BODY_FONT):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(size)
    p.font.color.rgb = color
    p.font.bold = bold
    p.font.name = font
    p.alignment = align
    return txBox

def bl(slide, left, top, width, height, items, size=16, color=TEXT_DARK):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = item
        p.font.size = Pt(size)
        p.font.color.rgb = color
        p.font.name = BODY_FONT
        p.space_before = Pt(4)
        p.space_after = Pt(4)
    return txBox

# ═══════════════════════════════════════════════════════════════
# SLIDE 1 - Title
# ═══════════════════════════════════════════════════════════════
s = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(s, BG_WHITE)
hbar(s, Inches(0), Inches(0), prs.slide_width, Inches(0.08), ACCENT1)
tb(s, Inches(1), Inches(1.8), Inches(11), Inches(1.2),
   "Copilot Studio Agent Academy", size=46, bold=True, color=DK2,
   align=PP_ALIGN.CENTER, font=HEADING_FONT)
tb(s, Inches(1), Inches(3.2), Inches(11), Inches(0.8),
   "Master the Art of Building Agents with Microsoft Copilot Studio",
   size=24, color=TEXT_MED, align=PP_ALIGN.CENTER)
tb(s, Inches(1), Inches(4.4), Inches(11), Inches(0.6),
   "Recruit  \u2022  Operative  \u2022  Commander  \u2022  Special Ops",
   size=18, color=ACCENT1, align=PP_ALIGN.CENTER, bold=True)
hbar(s, Inches(0), Inches(7.42), prs.slide_width, Inches(0.08), ACCENT1)

# ═══════════════════════════════════════════════════════════════
# SLIDE 2 - Training Overview
# ═══════════════════════════════════════════════════════════════
s = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(s, BG_WHITE)
hbar(s, Inches(0), Inches(0), prs.slide_width, Inches(0.08), ACCENT1)
tb(s, Inches(0.8), Inches(0.4), Inches(11), Inches(0.7),
   "Training Overview", size=32, bold=True, color=DK2, font=HEADING_FONT)

cards = [
    ("\U0001F7E2 Recruit", "Foundational", ACCENT1,
     ["Introduction to AI agents & LLMs",
      "Copilot Studio fundamentals",
      "Topics, Adaptive Cards, agent flows",
      "Event triggers & publishing",
      "Licensing & cost management"]),
    ("\U0001F535 Operative", "Enterprise-Scale", ACCENT2,
     ["Multi-agent orchestration",
      "AI safety & content moderation",
      "Multimodal prompts & Dataverse grounding",
      "MCP server integration",
      "User feedback & analytics"]),
    ("\U0001F7E1 Commander", "Production Mastery", ACCENT4,
     ["Computer-using agents & code interpreter",
      "Voice-enabled agents & localization",
      "Azure AI & bring-your-own-model",
      "Governance, auth & DLP",
      "Deployment pipelines & ALM"]),
    ("\U0001F6E1\uFE0F Special Ops", "Focused Missions", ACCENT3,
     ["Standalone one-off topics",
      "No prerequisites required",
      "MCP deep-dives",
      "Platform CLI integrations",
      "Rapid skill sharpening"]),
]
cw = Inches(2.8); ch = Inches(4.8); gap = Inches(0.28)
total_w = 4 * cw + 3 * gap
sx = (prs.slide_width - total_w) // 2
for i, (title, subtitle, accent, blist) in enumerate(cards):
    left = sx + i * (cw + gap)
    top = Inches(1.5)
    add_rect(s, left, top, cw, ch, CARD_BG, 0.05)
    hbar(s, left, top, cw, Inches(0.06), accent)
    tb(s, left + Inches(0.2), top + Inches(0.2), cw - Inches(0.4), Inches(0.5),
       title, size=20, bold=True, color=accent, font=HEADING_FONT)
    tb(s, left + Inches(0.2), top + Inches(0.7), cw - Inches(0.4), Inches(0.4),
       subtitle, size=14, color=TEXT_LIGHT)
    bl(s, left + Inches(0.2), top + Inches(1.2), cw - Inches(0.4), ch - Inches(1.5),
       [f"\u2022  {b}" for b in blist], size=13, color=TEXT_MED)

# ═══════════════════════════════════════════════════════════════
# SLIDE 3 - What Are AI Agents?
# ═══════════════════════════════════════════════════════════════
s = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(s, BG_WHITE)
hbar(s, Inches(0), Inches(0), prs.slide_width, Inches(0.08), ACCENT1)
tb(s, Inches(0.8), Inches(0.4), Inches(11), Inches(0.7),
   "What Are AI Agents?", size=32, bold=True, color=DK2, font=HEADING_FONT)
for i, (title, desc) in enumerate([
    ("Large Language Models (LLMs)", "Foundation of agent intelligence \u2014 tokenization, context windows, prompting"),
    ("Conversational Agents", "Interactive agents that respond to user messages in real-time chat"),
    ("Autonomous Agents", "Event-driven agents that act independently without user input"),
    ("Retrieval-Augmented Generation", "Agents grounded with enterprise data for accurate, up-to-date answers"),
]):
    top = Inches(1.5) + i * Inches(1.4)
    hbar(s, Inches(0.8), top, Inches(0.08), Inches(1.0), ACCENT1)
    tb(s, Inches(1.15), top, Inches(10), Inches(0.5), title, size=22,
       bold=True, color=DK2, font=HEADING_FONT)
    tb(s, Inches(1.15), top + Inches(0.5), Inches(10), Inches(0.5), desc, size=16, color=TEXT_MED)

# ═══════════════════════════════════════════════════════════════
# SLIDE 4 - Core Building Blocks
# ═══════════════════════════════════════════════════════════════
s = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(s, BG_WHITE)
hbar(s, Inches(0), Inches(0), prs.slide_width, Inches(0.08), ACCENT1)
tb(s, Inches(0.8), Inches(0.4), Inches(11), Inches(0.7),
   "Copilot Studio: Four Core Building Blocks", size=32, bold=True, color=DK2, font=HEADING_FONT)
blocks = [
    ("\U0001F4DA Knowledge", "Custom instructions and grounding data sources\n(SharePoint, Dataverse, websites, documents)"),
    ("\U0001F527 Tools & Actions", "1,400+ Power Platform connectors, APIs,\nagent flows, and custom integrations"),
    ("\U0001F4AC Topics", "Structured conversation flows with triggers,\nbranching logic, and dynamic variables"),
    ("\U0001F4DD Instructions", "Natural-language behavior guides that shape\nhow the agent reasons and responds"),
]
bw = Inches(5.5); bh = Inches(1.9)
c1 = Inches(0.8); c2 = Inches(6.8)
for i, (title, desc) in enumerate(blocks):
    col = c1 if i < 2 else c2
    row = Inches(1.6) + (i % 2) * (bh + Inches(0.3))
    add_rect(s, col, row, bw, bh, CARD_BG, 0.04)
    hbar(s, col, row, Inches(0.08), bh, ACCENT1)
    tb(s, col + Inches(0.3), row + Inches(0.15), bw - Inches(0.6), Inches(0.5),
       title, size=22, bold=True, color=DK2, font=HEADING_FONT)
    tb(s, col + Inches(0.3), row + Inches(0.7), bw - Inches(0.6), Inches(1.0),
       desc, size=15, color=TEXT_MED)

# ═══════════════════════════════════════════════════════════════
# SLIDE 5 - Topics, Adaptive Cards & Agent Flows
# ═══════════════════════════════════════════════════════════════
s = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(s, BG_WHITE)
hbar(s, Inches(0), Inches(0), prs.slide_width, Inches(0.08), ACCENT1)
tb(s, Inches(0.8), Inches(0.4), Inches(11), Inches(0.7),
   "Topics, Adaptive Cards & Agent Flows", size=32, bold=True, color=DK2, font=HEADING_FONT)
sections = [
    ("Topics & Triggers", ACCENT1,
     ["Trigger phrases route user intent to the right conversation",
      "Nodes: message, question, action, condition, variable",
      "Power Fx for dynamic logic and branching",
      "Event triggers enable autonomous, proactive behavior"]),
    ("Adaptive Cards", ACCENT3,
     ["Interactive JSON-based UI rendered across channels",
      "Rich input collection (forms, choices, dates)",
      "Dynamic content with Power Fx formulas",
      "Drag-and-drop designer for rapid prototyping"]),
    ("Agent Flows", ACCENT2,
     ["Deterministic automation workflows inside agents",
      "1,400+ connectors for business system integration",
      "AI actions: document reading, summarization",
      "End-to-end process automation without human intervention"]),
]
cw = Inches(3.7)
for i, (title, accent, blist) in enumerate(sections):
    left = Inches(0.6) + i * (cw + Inches(0.3))
    top = Inches(1.5)
    add_rect(s, left, top, cw, Inches(5.0), CARD_BG, 0.04)
    hbar(s, left, top, cw, Inches(0.06), accent)
    tb(s, left + Inches(0.2), top + Inches(0.2), cw - Inches(0.4), Inches(0.5),
       title, size=20, bold=True, color=accent, font=HEADING_FONT)
    bl(s, left + Inches(0.2), top + Inches(0.9), cw - Inches(0.4), Inches(3.8),
       [f"\u2022  {b}" for b in blist], size=14, color=TEXT_MED)

# ═══════════════════════════════════════════════════════════════
# SLIDE 6 - Multi-Agent Architecture
# ═══════════════════════════════════════════════════════════════
s = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(s, BG_WHITE)
hbar(s, Inches(0), Inches(0), prs.slide_width, Inches(0.08), ACCENT2)
tb(s, Inches(0.8), Inches(0.4), Inches(11), Inches(0.7),
   "Multi-Agent Architecture", size=32, bold=True, color=DK2, font=HEADING_FONT)
tb(s, Inches(0.8), Inches(1.3), Inches(11), Inches(0.6),
   "Design patterns for specialized agents working collaboratively", size=18, color=TEXT_MED)
pw = Inches(3.6); ph = Inches(3.2)
total = 3 * pw + 2 * Inches(0.4)
sx = (prs.slide_width - total) // 2
for i, (title, desc) in enumerate([
    ("Hub & Spoke", "Central orchestrator delegates\nto specialized child agents"),
    ("Pipeline", "Agents hand off sequentially\nin a processing chain"),
    ("Collaborative", "Agents share context and\ncoordinate through Dataverse"),
]):
    left = sx + i * (pw + Inches(0.4))
    top = Inches(2.2)
    add_rect(s, left, top, pw, ph, CARD_BG, 0.05)
    hbar(s, left, top, pw, Inches(0.06), ACCENT2)
    tb(s, left + Inches(0.3), top + Inches(0.3), pw - Inches(0.6), Inches(0.5),
       title, size=22, bold=True, color=ACCENT2, align=PP_ALIGN.CENTER, font=HEADING_FONT)
    tb(s, left + Inches(0.3), top + Inches(1.0), pw - Inches(0.6), Inches(1.5),
       desc, size=16, color=TEXT_MED, align=PP_ALIGN.CENTER)
bl(s, Inches(0.8), Inches(5.8), Inches(11), Inches(1.2),
   ["\u2022  Child agents vs. connected agents     \u2022  Shared conversation context via Dataverse     \u2022  Orchestration strategies for complex workflows"],
   size=15, color=TEXT_LIGHT)

# ═══════════════════════════════════════════════════════════════
# SLIDE 7 - AI Safety & Responsible AI
# ═══════════════════════════════════════════════════════════════
s = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(s, BG_WHITE)
hbar(s, Inches(0), Inches(0), prs.slide_width, Inches(0.08), ACCENT3)
tb(s, Inches(0.8), Inches(0.4), Inches(11), Inches(0.7),
   "AI Safety & Responsible AI", size=32, bold=True, color=DK2, font=HEADING_FONT)
principles = [
    ("Fairness", "Equitable treatment across\nall user groups"),
    ("Reliability", "Consistent, predictable\nbehavior at scale"),
    ("Privacy", "Data protection and\nminimal data collection"),
    ("Inclusiveness", "Accessible to users of\nall abilities"),
    ("Transparency", "Clear AI disclosure\nto end users"),
    ("Accountability", "Audit trails and\nhuman oversight"),
]
pw = Inches(1.85); ph = Inches(2.0); cols = 6
total = cols * pw + (cols - 1) * Inches(0.2)
sx = (prs.slide_width - total) // 2
for i, (title, desc) in enumerate(principles):
    left = sx + i * (pw + Inches(0.2))
    top = Inches(1.5)
    add_rect(s, left, top, pw, ph, CARD_BG, 0.06)
    hbar(s, left, top, pw, Inches(0.05), ACCENT3)
    tb(s, left + Inches(0.1), top + Inches(0.15), pw - Inches(0.2), Inches(0.4),
       title, size=16, bold=True, color=ACCENT3, align=PP_ALIGN.CENTER, font=HEADING_FONT)
    tb(s, left + Inches(0.1), top + Inches(0.7), pw - Inches(0.2), Inches(1.0),
       desc, size=12, color=TEXT_MED, align=PP_ALIGN.CENTER)
tb(s, Inches(0.8), Inches(3.9), Inches(11), Inches(0.5),
   "Built-In Safety Mechanisms", size=22, bold=True, color=DK2, font=HEADING_FONT)
bl(s, Inches(0.8), Inches(4.5), Inches(11), Inches(2.5),
   ["\u2022  Responsible AI content filtering with configurable severity levels",
    "\u2022  Unknown intent fallback to prevent hallucination on off-topic queries",
    "\u2022  Custom safety responses and content moderation categories",
    "\u2022  Agent instructions as guardrails for tone, scope, and data handling",
    "\u2022  AI transparency disclosure to inform users they are interacting with AI"],
   size=15, color=TEXT_MED)

# ═══════════════════════════════════════════════════════════════
# SLIDE 8 - MCP & Integrations
# ═══════════════════════════════════════════════════════════════
s = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(s, BG_WHITE)
hbar(s, Inches(0), Inches(0), prs.slide_width, Inches(0.08), ACCENT1)
tb(s, Inches(0.8), Inches(0.4), Inches(11), Inches(0.7),
   "Model Context Protocol (MCP) & Integrations", size=32, bold=True, color=DK2, font=HEADING_FONT)
tb(s, Inches(0.8), Inches(1.3), Inches(11), Inches(0.6),
   "A universal standard for connecting AI agents to tools and data sources", size=18, color=TEXT_MED)
lx = Inches(0.8); rx = Inches(7.0); cw = Inches(5.6)
for col_x, title, blist in [
    (lx, "Pre-Built MCP Servers",
     ["\u2022  Outlook Calendar \u2014 scheduling & availability",
      "\u2022  Microsoft Teams \u2014 messaging & collaboration",
      "\u2022  SharePoint \u2014 document & knowledge access",
      "\u2022  Dataverse \u2014 structured business data",
      "\u2022  Dynamics 365 \u2014 CRM & ERP integration",
      "\u2022  Microsoft Fabric \u2014 analytics & data lakehouse"]),
    (rx, "Enterprise Controls",
     ["\u2022  MCP onboarding wizard for guided setup",
      "\u2022  Authentication: API Key & OAuth 2.0",
      "\u2022  Selective tool enablement per agent",
      "\u2022  Centralized management via M365 admin center",
      "\u2022  Custom connector integration",
      "\u2022  Governance & security compliance"]),
]:
    add_rect(s, col_x, Inches(2.1), cw, Inches(4.5), CARD_BG, 0.04)
    hbar(s, col_x, Inches(2.1), Inches(0.08), Inches(4.5), ACCENT1)
    tb(s, col_x + Inches(0.3), Inches(2.3), cw - Inches(0.6), Inches(0.5),
       title, size=20, bold=True, color=ACCENT1, font=HEADING_FONT)
    bl(s, col_x + Inches(0.3), Inches(3.0), cw - Inches(0.6), Inches(3.5),
       blist, size=14, color=TEXT_MED)

# ═══════════════════════════════════════════════════════════════
# SLIDE 9 - Advanced Capabilities
# ═══════════════════════════════════════════════════════════════
s = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(s, BG_WHITE)
hbar(s, Inches(0), Inches(0), prs.slide_width, Inches(0.08), ACCENT4)
tb(s, Inches(0.8), Inches(0.4), Inches(11), Inches(0.7),
   "Advanced Capabilities", size=32, bold=True, color=DK2, font=HEADING_FONT)
capabilities = [
    ("\U0001F5A5\uFE0F  Computer-Using Agents", ACCENT1,
     "Automate apps & websites with virtual\nmouse/keyboard. Secure credentials\nvia Azure Key Vault."),
    ("\U0001F4BB  Code Interpreter", ACCENT2,
     "Python sandbox for data analysis,\nchart generation, forecasting,\nand file creation."),
    ("\U0001F3A4  Voice-Enabled Agents", ACCENT3,
     "IVR phone handling, speech & DTMF\ninput, SSML voice customization,\ncall transfer & routing."),
    ("\U0001F30D  Localization", ACCENT5,
     "Multi-language support with automatic\ndetection, JSON/ResX translation,\nand regional formatting."),
    ("\U0001F9E0  Azure AI & BYOM", ACCENT4,
     "Azure AI Search, AI Foundry,\nbring-your-own fine-tuned models,\nand enterprise data integration."),
    ("\U0001F91D  Handoff to Humans", ACCENT2,
     "Seamless escalation with context\npreservation. Integrates with\nDynamics 365, ServiceNow & more."),
]
cw = Inches(3.7); ch = Inches(2.4)
for i, (title, accent, desc) in enumerate(capabilities):
    col = i % 3; row = i // 3
    left = Inches(0.6) + col * (cw + Inches(0.3))
    top = Inches(1.5) + row * (ch + Inches(0.3))
    add_rect(s, left, top, cw, ch, CARD_BG, 0.04)
    hbar(s, left, top, cw, Inches(0.05), accent)
    tb(s, left + Inches(0.2), top + Inches(0.15), cw - Inches(0.4), Inches(0.5),
       title, size=18, bold=True, color=accent, font=HEADING_FONT)
    tb(s, left + Inches(0.2), top + Inches(0.7), cw - Inches(0.4), Inches(1.5),
       desc, size=14, color=TEXT_MED)

# ═══════════════════════════════════════════════════════════════
# SLIDE 10 - Governance, Security & Deployment
# ═══════════════════════════════════════════════════════════════
s = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(s, BG_WHITE)
hbar(s, Inches(0), Inches(0), prs.slide_width, Inches(0.08), ACCENT2)
tb(s, Inches(0.8), Inches(0.4), Inches(11), Inches(0.7),
   "Governance, Security & Deployment", size=32, bold=True, color=DK2, font=HEADING_FONT)
lx = Inches(0.8); mx = Inches(4.7); rx = Inches(8.6)
cw = Inches(3.6); ch = Inches(5.0)
for col_x, title, accent, blist in [
    (lx, "\U0001F6E1\uFE0F  Governance", ACCENT1,
     ["\u2022  SSO with Azure Entra ID",
      "\u2022  Manual auth for API access",
      "\u2022  DLP policies for data protection",
      "\u2022  Prevent anonymous agent access",
      "\u2022  Multi-channel security controls"]),
    (mx, "\U0001F50D  Test & Monitor", ACCENT3,
     ["\u2022  Real-time Activity maps",
      "\u2022  Agent evaluation framework",
      "\u2022  Automated test sets & profiles",
      "\u2022  Application Insights telemetry",
      "\u2022  Power BI analytics dashboards"]),
    (rx, "\U0001F680  Deploy", ACCENT2,
     ["\u2022  Solutions (managed & unmanaged)",
      "\u2022  Environment strategy: dev/test/prod",
      "\u2022  Power Platform Pipelines",
      "\u2022  OBO authentication & sharing roles",
      "\u2022  Automated ALM at enterprise scale"]),
]:
    add_rect(s, col_x, Inches(1.5), cw, ch, CARD_BG, 0.04)
    hbar(s, col_x, Inches(1.5), cw, Inches(0.05), accent)
    tb(s, col_x + Inches(0.2), Inches(1.7), cw - Inches(0.4), Inches(0.5),
       title, size=20, bold=True, color=accent, font=HEADING_FONT)
    bl(s, col_x + Inches(0.2), Inches(2.4), cw - Inches(0.4), Inches(3.5),
       blist, size=14, color=TEXT_MED)

# ═══════════════════════════════════════════════════════════════
# SLIDE 11 - Model Selection
# ═══════════════════════════════════════════════════════════════
s = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(s, BG_WHITE)
hbar(s, Inches(0), Inches(0), prs.slide_width, Inches(0.08), ACCENT1)
tb(s, Inches(0.8), Inches(0.4), Inches(11), Inches(0.7),
   "Model Selection & Intelligence", size=32, bold=True, color=DK2, font=HEADING_FONT)
tb(s, Inches(0.8), Inches(1.3), Inches(11), Inches(0.5),
   "Choose the right AI model for each agent\u2019s use case", size=18, color=TEXT_MED)
mw = Inches(3.6); mh = Inches(2.6)
total = 3 * mw + 2 * Inches(0.4)
sx = (prs.slide_width - total) // 2
for i, (title, desc) in enumerate([
    ("Deep Models", "Complex reasoning, multi-step analysis.\nHigher latency, higher cost.\ne.g. GPT-5, Claude Opus"),
    ("Auto (Balanced)", "Platform selects the best model\nautomatically based on task.\nRecommended default."),
    ("General Models", "Fast responses, lower cost.\nGreat for simple Q&A and routing.\ne.g. GPT-4.1, Claude Sonnet"),
]):
    left = sx + i * (mw + Inches(0.4))
    top = Inches(2.2)
    add_rect(s, left, top, mw, mh, CARD_BG, 0.05)
    hbar(s, left, top, mw, Inches(0.05), ACCENT1)
    tb(s, left + Inches(0.3), top + Inches(0.2), mw - Inches(0.6), Inches(0.5),
       title, size=20, bold=True, color=ACCENT1, align=PP_ALIGN.CENTER, font=HEADING_FONT)
    tb(s, left + Inches(0.3), top + Inches(0.85), mw - Inches(0.6), Inches(1.5),
       desc, size=14, color=TEXT_MED, align=PP_ALIGN.CENTER)
tb(s, Inches(0.8), Inches(5.2), Inches(11), Inches(0.5),
   "Key Considerations", size=22, bold=True, color=DK2, font=HEADING_FONT)
bl(s, Inches(0.8), Inches(5.8), Inches(11), Inches(1.2),
   ["\u2022  Latency vs. quality trade-offs per use case",
    "\u2022  Multimodal prompts for document & image analysis (PDFs, resumes, forms)",
    "\u2022  Dataverse grounding injects live business data into model context",
    "\u2022  Temperature settings control response consistency vs. creativity"],
   size=15, color=TEXT_MED)

# ═══════════════════════════════════════════════════════════════
# SLIDE 12 - Human-in-the-Loop & Feedback
# ═══════════════════════════════════════════════════════════════
s = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(s, BG_WHITE)
hbar(s, Inches(0), Inches(0), prs.slide_width, Inches(0.08), ACCENT5)
tb(s, Inches(0.8), Inches(0.4), Inches(11), Inches(0.7),
   "Human-in-the-Loop & Continuous Improvement", size=32, bold=True, color=DK2, font=HEADING_FONT)
lx = Inches(0.8); rx = Inches(7.0); cw = Inches(5.6); ch = Inches(4.8)
for col_x, title, blist in [
    (lx, "Human-in-the-Loop Approvals",
     ["\u2022  Multi-stage approval workflows",
      "\u2022  Mix AI and human decision stages",
      "\u2022  Dynamic routing with conditions",
      "\u2022  Request for Information (RFI) actions",
      "\u2022  Approvals center for reviewers",
      "\u2022  Handoff to live agents (Dynamics 365,\n   ServiceNow, Salesforce, LivePerson)"]),
    (rx, "User Feedback & Analytics",
     ["\u2022  Built-in thumbs-up/down reactions",
      "\u2022  Custom Adaptive Card feedback forms",
      "\u2022  CSAT ratings and satisfaction scoring",
      "\u2022  Analytics dashboard for trends",
      "\u2022  Azure Application Insights telemetry",
      "\u2022  Data-driven continuous improvement"]),
]:
    add_rect(s, col_x, Inches(1.5), cw, ch, CARD_BG, 0.04)
    hbar(s, col_x, Inches(1.5), Inches(0.08), ch, ACCENT5)
    tb(s, col_x + Inches(0.3), Inches(1.7), cw - Inches(0.6), Inches(0.5),
       title, size=20, bold=True, color=ACCENT5, font=HEADING_FONT)
    bl(s, col_x + Inches(0.3), Inches(2.4), cw - Inches(0.6), Inches(3.5),
       blist, size=14, color=TEXT_MED)

# ═══════════════════════════════════════════════════════════════
# SLIDE 13 - Publishing & Licensing
# ═══════════════════════════════════════════════════════════════
s = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(s, BG_WHITE)
hbar(s, Inches(0), Inches(0), prs.slide_width, Inches(0.08), ACCENT1)
tb(s, Inches(0.8), Inches(0.4), Inches(11), Inches(0.7),
   "Publishing & Licensing", size=32, bold=True, color=DK2, font=HEADING_FONT)
lx = Inches(0.8); rx = Inches(7.0); cw = Inches(5.6); ch = Inches(4.8)
for col_x, title, blist in [
    (lx, "Multi-Channel Publishing",
     ["\u2022  Microsoft Teams",
      "\u2022  Microsoft 365 Copilot",
      "\u2022  Web & SharePoint embed",
      "\u2022  Mobile channels",
      "\u2022  Phone / IVR (voice-enabled)",
      "\u2022  Channel-specific capabilities"]),
    (rx, "Copilot Credits & Licensing",
     ["\u2022  Copilot Credits = universal usage metric",
      "\u2022  Pay-as-you-go billing option",
      "\u2022  Monthly Capacity Packs (subscription)",
      "\u2022  Annual Pre-Purchase Plans",
      "\u2022  M365 Copilot license benefits included",
      "\u2022  Fair-use limits & cost management"]),
]:
    add_rect(s, col_x, Inches(1.5), cw, ch, CARD_BG, 0.04)
    hbar(s, col_x, Inches(1.5), Inches(0.08), ch, ACCENT1)
    tb(s, col_x + Inches(0.3), Inches(1.7), cw - Inches(0.6), Inches(0.5),
       title, size=20, bold=True, color=ACCENT1, font=HEADING_FONT)
    bl(s, col_x + Inches(0.3), Inches(2.4), cw - Inches(0.6), Inches(3.5),
       blist, size=14, color=TEXT_MED)

# ═══════════════════════════════════════════════════════════════
# SLIDE 14 - Key Takeaways
# ═══════════════════════════════════════════════════════════════
s = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(s, BG_WHITE)
hbar(s, Inches(0), Inches(0), prs.slide_width, Inches(0.08), ACCENT3)
tb(s, Inches(0.8), Inches(0.4), Inches(11), Inches(0.7),
   "Key Takeaways", size=32, bold=True, color=DK2, font=HEADING_FONT)
for i, text in enumerate([
    "Copilot Studio is the platform for building enterprise AI agents \u2014 from simple chatbots to\nautonomous multi-agent systems that integrate across the entire Microsoft ecosystem.",
    "Four building blocks \u2014 Knowledge, Tools, Topics, Instructions \u2014 combine to create agents\nthat reason, act, and learn from enterprise data.",
    "Multi-agent architectures (Hub & Spoke, Pipeline, Collaborative) let you decompose complex\nworkflows into specialized, manageable agents.",
    "Responsible AI is baked in \u2014 content moderation, safety guardrails, transparency disclosures,\nand human-in-the-loop approvals keep agents safe and accountable.",
    "MCP provides a universal integration standard connecting agents to 1,400+ connectors,\nMicrosoft 365 services, and custom APIs.",
    "Enterprise-grade governance \u2014 SSO, DLP, ALM pipelines, and multi-environment deployment\ntake agents from prototype to production at scale.",
]):
    top = Inches(1.4) + i * Inches(0.95)
    hbar(s, Inches(0.8), top + Inches(0.05), Inches(0.08), Inches(0.6), ACCENT3)
    tb(s, Inches(1.15), top, Inches(11.3), Inches(0.85), text, size=15, color=TEXT_MED)

# ═══════════════════════════════════════════════════════════════
# SLIDE 15 - Get Started
# ═══════════════════════════════════════════════════════════════
s = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(s, BG_WHITE)
hbar(s, Inches(0), Inches(0), prs.slide_width, Inches(0.08), ACCENT1)
tb(s, Inches(1), Inches(2.0), Inches(11), Inches(1.0),
   "Start Your Mission", size=44, bold=True, color=DK2,
   align=PP_ALIGN.CENTER, font=HEADING_FONT)
tb(s, Inches(1), Inches(3.3), Inches(11), Inches(0.8),
   "https://aka.ms/agent-academy", size=28, color=ACCENT1,
   align=PP_ALIGN.CENTER, bold=True)
tb(s, Inches(1), Inches(4.5), Inches(11), Inches(1.0),
   "Recruit  \u2192  Operative  \u2192  Commander",
   size=22, color=TEXT_MED, align=PP_ALIGN.CENTER)
hbar(s, Inches(0), Inches(7.42), prs.slide_width, Inches(0.08), ACCENT1)

# ── Save initial PPTX ─────────────────────────────────────────
tmp_path = r"c:\repos\agent-academy\Copilot_Studio_Agent_Academy_tmp.pptx"
output_path = r"c:\repos\agent-academy\Copilot_Studio_Agent_Academy.pptx"
prs.save(tmp_path)
print("Saved initial PPTX, injecting AIWorkshopTheme...")

# ═══════════════════════════════════════════════════════════════
# Phase 2: Inject theme XML from AIWorkshopTheme.thmx
# ═══════════════════════════════════════════════════════════════
thmx_path = r"c:\repos\agent-academy\AIWorkshopTheme.thmx"

with zipfile.ZipFile(thmx_path, 'r') as tz:
    theme_xml = tz.read('theme/theme/theme1.xml')

with zipfile.ZipFile(tmp_path, 'r') as zin:
    with zipfile.ZipFile(output_path, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.namelist():
            data = zin.read(item)
            if item == 'ppt/theme/theme1.xml':
                zout.writestr(item, theme_xml)
                print(f"  Replaced: {item}")
            else:
                zout.writestr(item, data)

os.remove(tmp_path)
print(f"\nDone! Saved to {output_path}")
print("Theme applied: Data & AI Day - Light (AIWorkshopTheme.thmx)")
