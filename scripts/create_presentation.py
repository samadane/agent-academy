"""Generate a PowerPoint presentation summarizing Copilot Studio Agent Academy."""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

# ── Color palette ──────────────────────────────────────────────
DARK_BG      = RGBColor(0x1B, 0x1B, 0x1B)
ACCENT_BLUE  = RGBColor(0x00, 0x78, 0xD4)
ACCENT_GREEN = RGBColor(0x10, 0x7C, 0x10)
ACCENT_GOLD  = RGBColor(0xFF, 0xB9, 0x00)
ACCENT_PURPLE= RGBColor(0x88, 0x61, 0xD0)
WHITE        = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_GRAY   = RGBColor(0xCC, 0xCC, 0xCC)
MED_GRAY     = RGBColor(0x99, 0x99, 0x99)
CARD_BG      = RGBColor(0x2D, 0x2D, 0x2D)

def set_slide_bg(slide, color):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color

def add_shape_rect(slide, left, top, width, height, fill_color, corner_radius=None):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    shape.line.fill.background()
    if corner_radius:
        shape.adjustments[0] = corner_radius
    return shape

def add_textbox(slide, left, top, width, height, text, font_size=18,
                color=WHITE, bold=False, alignment=PP_ALIGN.LEFT, font_name="Segoe UI"):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.color.rgb = color
    p.font.bold = bold
    p.font.name = font_name
    p.alignment = alignment
    return txBox

def add_bullet_slide_content(slide, left, top, width, height, bullets, font_size=16, color=WHITE):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    for i, bullet in enumerate(bullets):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.text = bullet
        p.font.size = Pt(font_size)
        p.font.color.rgb = color
        p.font.name = "Segoe UI"
        p.space_before = Pt(6)
        p.space_after = Pt(6)
        p.level = 0
    return txBox

def accent_bar(slide, left, top, width, height, color):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    return shape

# ═══════════════════════════════════════════════════════════════
# SLIDE 1 — Title
# ═══════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_slide_bg(slide, DARK_BG)
accent_bar(slide, Inches(0), Inches(0), prs.slide_width, Inches(0.06), ACCENT_BLUE)
add_textbox(slide, Inches(1), Inches(1.8), Inches(11), Inches(1.2),
            "Copilot Studio Agent Academy", font_size=44, bold=True, color=WHITE,
            alignment=PP_ALIGN.CENTER)
add_textbox(slide, Inches(1), Inches(3.2), Inches(11), Inches(0.8),
            "Master the Art of Building Agents with Microsoft Copilot Studio",
            font_size=24, color=LIGHT_GRAY, alignment=PP_ALIGN.CENTER)
add_textbox(slide, Inches(1), Inches(4.4), Inches(11), Inches(0.6),
            "Recruit  \u2022  Operative  \u2022  Commander  \u2022  Special Ops",
            font_size=18, color=ACCENT_BLUE, alignment=PP_ALIGN.CENTER, bold=True)
accent_bar(slide, Inches(0), Inches(7.44), prs.slide_width, Inches(0.06), ACCENT_BLUE)

# ═══════════════════════════════════════════════════════════════
# SLIDE 2 — Training Overview / Progression
# ═══════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(slide, DARK_BG)
accent_bar(slide, Inches(0), Inches(0), prs.slide_width, Inches(0.06), ACCENT_BLUE)
add_textbox(slide, Inches(0.8), Inches(0.4), Inches(11), Inches(0.7),
            "Training Overview", font_size=32, bold=True, color=WHITE)

# Cards for each rank
cards = [
    ("\U0001F7E2 Recruit", "Foundational", ACCENT_GREEN,
     ["Introduction to AI agents & LLMs",
      "Copilot Studio fundamentals",
      "Topics, Adaptive Cards, agent flows",
      "Event triggers & publishing",
      "Licensing & cost management"]),
    ("\U0001F535 Operative", "Enterprise-Scale", ACCENT_BLUE,
     ["Multi-agent orchestration",
      "AI safety & content moderation",
      "Multimodal prompts & Dataverse grounding",
      "MCP server integration",
      "User feedback & analytics"]),
    ("\U0001F7E1 Commander", "Production Mastery", ACCENT_GOLD,
     ["Computer-using agents & code interpreter",
      "Voice-enabled agents & localization",
      "Azure AI & bring-your-own-model",
      "Governance, auth & DLP",
      "Deployment pipelines & ALM"]),
    ("\U0001F6E1\uFE0F Special Ops", "Focused Missions", ACCENT_PURPLE,
     ["Standalone one-off topics",
      "No prerequisites required",
      "MCP deep-dives",
      "Platform CLI integrations",
      "Rapid skill sharpening"]),
]

card_width = Inches(2.8)
card_height = Inches(4.8)
gap = Inches(0.28)
total_w = 4 * card_width + 3 * gap
start_x = (prs.slide_width - total_w) // 2

for i, (title, subtitle, color, bullets) in enumerate(cards):
    left = start_x + i * (card_width + gap)
    top = Inches(1.5)
    add_shape_rect(slide, left, top, card_width, card_height, CARD_BG, 0.05)
    accent_bar(slide, left, top, card_width, Inches(0.06), color)
    add_textbox(slide, left + Inches(0.2), top + Inches(0.2), card_width - Inches(0.4), Inches(0.5),
                title, font_size=20, bold=True, color=color)
    add_textbox(slide, left + Inches(0.2), top + Inches(0.7), card_width - Inches(0.4), Inches(0.4),
                subtitle, font_size=14, color=MED_GRAY)
    add_bullet_slide_content(slide, left + Inches(0.2), top + Inches(1.2),
                             card_width - Inches(0.4), card_height - Inches(1.5),
                             [f"\u2022  {b}" for b in bullets], font_size=13, color=LIGHT_GRAY)

# ═══════════════════════════════════════════════════════════════
# SLIDE 3 — What Are Agents?
# ═══════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(slide, DARK_BG)
accent_bar(slide, Inches(0), Inches(0), prs.slide_width, Inches(0.06), ACCENT_GREEN)
add_textbox(slide, Inches(0.8), Inches(0.4), Inches(11), Inches(0.7),
            "What Are AI Agents?", font_size=32, bold=True, color=WHITE)

concepts = [
    ("Large Language Models (LLMs)", "Foundation of agent intelligence — tokenization, context windows, prompting"),
    ("Conversational Agents", "Interactive agents that respond to user messages in real-time chat"),
    ("Autonomous Agents", "Event-driven agents that act independently without user input"),
    ("Retrieval-Augmented Generation", "Agents grounded with enterprise data for accurate, up-to-date answers"),
]

for i, (title, desc) in enumerate(concepts):
    top = Inches(1.5) + i * Inches(1.4)
    accent_bar(slide, Inches(0.8), top, Inches(0.08), Inches(1.0), ACCENT_GREEN)
    add_textbox(slide, Inches(1.1), top, Inches(10), Inches(0.5),
                title, font_size=22, bold=True, color=WHITE)
    add_textbox(slide, Inches(1.1), top + Inches(0.5), Inches(10), Inches(0.5),
                desc, font_size=16, color=LIGHT_GRAY)

# ═══════════════════════════════════════════════════════════════
# SLIDE 4 — Copilot Studio Core Building Blocks
# ═══════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(slide, DARK_BG)
accent_bar(slide, Inches(0), Inches(0), prs.slide_width, Inches(0.06), ACCENT_GREEN)
add_textbox(slide, Inches(0.8), Inches(0.4), Inches(11), Inches(0.7),
            "Copilot Studio: Four Core Building Blocks", font_size=32, bold=True, color=WHITE)

blocks = [
    ("\U0001F4DA Knowledge", "Custom instructions and grounding data sources\n(SharePoint, Dataverse, websites, documents)"),
    ("\U0001F527 Tools & Actions", "1,400+ Power Platform connectors, APIs,\nagent flows, and custom integrations"),
    ("\U0001F4AC Topics", "Structured conversation flows with triggers,\nbranching logic, and dynamic variables"),
    ("\U0001F4DD Instructions", "Natural-language behavior guides that shape\nhow the agent reasons and responds"),
]

bw = Inches(5.5)
bh = Inches(1.3)
col1_x = Inches(0.8)
col2_x = Inches(6.8)

for i, (title, desc) in enumerate(blocks):
    col = col1_x if i < 2 else col2_x
    row = Inches(1.6) + (i % 2) * Inches(2.6)
    add_shape_rect(slide, col, row, bw, bh + Inches(0.6), CARD_BG, 0.04)
    add_textbox(slide, col + Inches(0.3), row + Inches(0.15), bw - Inches(0.6), Inches(0.5),
                title, font_size=22, bold=True, color=ACCENT_GREEN)
    add_textbox(slide, col + Inches(0.3), row + Inches(0.7), bw - Inches(0.6), Inches(1.0),
                desc, font_size=15, color=LIGHT_GRAY)

# ═══════════════════════════════════════════════════════════════
# SLIDE 5 — Topics, Adaptive Cards & Agent Flows
# ═══════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(slide, DARK_BG)
accent_bar(slide, Inches(0), Inches(0), prs.slide_width, Inches(0.06), ACCENT_GREEN)
add_textbox(slide, Inches(0.8), Inches(0.4), Inches(11), Inches(0.7),
            "Topics, Adaptive Cards & Agent Flows", font_size=32, bold=True, color=WHITE)

sections = [
    ("Topics & Triggers",
     ["Trigger phrases route user intent to the right conversation",
      "Nodes: message, question, action, condition, variable",
      "Power Fx for dynamic logic and branching",
      "Event triggers enable autonomous, proactive behavior"]),
    ("Adaptive Cards",
     ["Interactive JSON-based UI rendered across channels",
      "Rich input collection (forms, choices, dates)",
      "Dynamic content with Power Fx formulas",
      "Drag-and-drop designer for rapid prototyping"]),
    ("Agent Flows",
     ["Deterministic automation workflows inside agents",
      "1,400+ connectors for business system integration",
      "AI actions: document reading, summarization",
      "End-to-end process automation without human intervention"]),
]

col_w = Inches(3.7)
for i, (title, bullets) in enumerate(sections):
    left = Inches(0.6) + i * (col_w + Inches(0.3))
    top = Inches(1.5)
    add_shape_rect(slide, left, top, col_w, Inches(5.0), CARD_BG, 0.04)
    accent_bar(slide, left, top, col_w, Inches(0.06), ACCENT_GREEN)
    add_textbox(slide, left + Inches(0.2), top + Inches(0.2), col_w - Inches(0.4), Inches(0.5),
                title, font_size=20, bold=True, color=ACCENT_GREEN)
    add_bullet_slide_content(slide, left + Inches(0.2), top + Inches(0.9),
                             col_w - Inches(0.4), Inches(3.8),
                             [f"\u2022  {b}" for b in bullets], font_size=14, color=LIGHT_GRAY)

# ═══════════════════════════════════════════════════════════════
# SLIDE 6 — Multi-Agent Architecture
# ═══════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(slide, DARK_BG)
accent_bar(slide, Inches(0), Inches(0), prs.slide_width, Inches(0.06), ACCENT_BLUE)
add_textbox(slide, Inches(0.8), Inches(0.4), Inches(11), Inches(0.7),
            "Multi-Agent Architecture", font_size=32, bold=True, color=WHITE)

add_textbox(slide, Inches(0.8), Inches(1.3), Inches(11), Inches(0.6),
            "Design patterns for specialized agents working collaboratively",
            font_size=18, color=LIGHT_GRAY)

patterns = [
    ("Hub & Spoke", "Central orchestrator delegates\nto specialized child agents"),
    ("Pipeline", "Agents hand off sequentially\nin a processing chain"),
    ("Collaborative", "Agents share context and\ncoordinate through Dataverse"),
]

pw = Inches(3.6)
ph = Inches(3.2)
total = 3 * pw + 2 * Inches(0.4)
sx = (prs.slide_width - total) // 2

for i, (title, desc) in enumerate(patterns):
    left = sx + i * (pw + Inches(0.4))
    top = Inches(2.2)
    add_shape_rect(slide, left, top, pw, ph, CARD_BG, 0.05)
    accent_bar(slide, left, top, pw, Inches(0.06), ACCENT_BLUE)
    add_textbox(slide, left + Inches(0.3), top + Inches(0.3), pw - Inches(0.6), Inches(0.5),
                title, font_size=22, bold=True, color=ACCENT_BLUE, alignment=PP_ALIGN.CENTER)
    add_textbox(slide, left + Inches(0.3), top + Inches(1.0), pw - Inches(0.6), Inches(1.5),
                desc, font_size=16, color=LIGHT_GRAY, alignment=PP_ALIGN.CENTER)

add_bullet_slide_content(slide, Inches(0.8), Inches(5.8), Inches(11), Inches(1.2),
    ["\u2022  Child agents vs. connected agents     \u2022  Shared conversation context via Dataverse     \u2022  Orchestration strategies for complex workflows"],
    font_size=15, color=MED_GRAY)

# ═══════════════════════════════════════════════════════════════
# SLIDE 7 — AI Safety & Responsible AI
# ═══════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(slide, DARK_BG)
accent_bar(slide, Inches(0), Inches(0), prs.slide_width, Inches(0.06), ACCENT_BLUE)
add_textbox(slide, Inches(0.8), Inches(0.4), Inches(11), Inches(0.7),
            "AI Safety & Responsible AI", font_size=32, bold=True, color=WHITE)

principles = [
    ("Fairness", "Equitable treatment across\nall user groups"),
    ("Reliability", "Consistent, predictable\nbehavior at scale"),
    ("Privacy", "Data protection and\nminimal data collection"),
    ("Inclusiveness", "Accessible to users of\nall abilities"),
    ("Transparency", "Clear AI disclosure\nto end users"),
    ("Accountability", "Audit trails and\nhuman oversight"),
]

pw = Inches(1.85)
ph = Inches(2.0)
cols = 6
total = cols * pw + (cols - 1) * Inches(0.2)
sx = (prs.slide_width - total) // 2

for i, (title, desc) in enumerate(principles):
    left = sx + i * (pw + Inches(0.2))
    top = Inches(1.5)
    add_shape_rect(slide, left, top, pw, ph, CARD_BG, 0.06)
    accent_bar(slide, left, top, pw, Inches(0.05), ACCENT_BLUE)
    add_textbox(slide, left + Inches(0.1), top + Inches(0.15), pw - Inches(0.2), Inches(0.4),
                title, font_size=16, bold=True, color=ACCENT_BLUE, alignment=PP_ALIGN.CENTER)
    add_textbox(slide, left + Inches(0.1), top + Inches(0.7), pw - Inches(0.2), Inches(1.0),
                desc, font_size=12, color=LIGHT_GRAY, alignment=PP_ALIGN.CENTER)

add_textbox(slide, Inches(0.8), Inches(3.9), Inches(11), Inches(0.5),
            "Built-In Safety Mechanisms", font_size=22, bold=True, color=WHITE)

mechanisms = [
    "\u2022  Responsible AI content filtering with configurable severity levels",
    "\u2022  Unknown intent fallback to prevent hallucination on off-topic queries",
    "\u2022  Custom safety responses and content moderation categories",
    "\u2022  Agent instructions as guardrails for tone, scope, and data handling",
    "\u2022  AI transparency disclosure to inform users they are interacting with AI",
]
add_bullet_slide_content(slide, Inches(0.8), Inches(4.5), Inches(11), Inches(2.5),
                         mechanisms, font_size=15, color=LIGHT_GRAY)

# ═══════════════════════════════════════════════════════════════
# SLIDE 8 — Model Context Protocol (MCP) & Integrations
# ═══════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(slide, DARK_BG)
accent_bar(slide, Inches(0), Inches(0), prs.slide_width, Inches(0.06), ACCENT_BLUE)
add_textbox(slide, Inches(0.8), Inches(0.4), Inches(11), Inches(0.7),
            "Model Context Protocol (MCP) & Integrations", font_size=32, bold=True, color=WHITE)

add_textbox(slide, Inches(0.8), Inches(1.3), Inches(11), Inches(0.6),
            "A universal standard for connecting AI agents to tools and data sources",
            font_size=18, color=LIGHT_GRAY)

left_x = Inches(0.8)
right_x = Inches(7.0)
cw = Inches(5.6)

add_shape_rect(slide, left_x, Inches(2.1), cw, Inches(4.5), CARD_BG, 0.04)
add_textbox(slide, left_x + Inches(0.3), Inches(2.3), cw - Inches(0.6), Inches(0.5),
            "Pre-Built MCP Servers", font_size=20, bold=True, color=ACCENT_BLUE)
add_bullet_slide_content(slide, left_x + Inches(0.3), Inches(3.0), cw - Inches(0.6), Inches(3.5),
    ["\u2022  Outlook Calendar — scheduling & availability",
     "\u2022  Microsoft Teams — messaging & collaboration",
     "\u2022  SharePoint — document & knowledge access",
     "\u2022  Dataverse — structured business data",
     "\u2022  Dynamics 365 — CRM & ERP integration",
     "\u2022  Microsoft Fabric — analytics & data lakehouse"],
    font_size=14, color=LIGHT_GRAY)

add_shape_rect(slide, right_x, Inches(2.1), cw, Inches(4.5), CARD_BG, 0.04)
add_textbox(slide, right_x + Inches(0.3), Inches(2.3), cw - Inches(0.6), Inches(0.5),
            "Enterprise Controls", font_size=20, bold=True, color=ACCENT_BLUE)
add_bullet_slide_content(slide, right_x + Inches(0.3), Inches(3.0), cw - Inches(0.6), Inches(3.5),
    ["\u2022  MCP onboarding wizard for guided setup",
     "\u2022  Authentication: API Key & OAuth 2.0",
     "\u2022  Selective tool enablement per agent",
     "\u2022  Centralized management via M365 admin center",
     "\u2022  Custom connector integration",
     "\u2022  Governance & security compliance"],
    font_size=14, color=LIGHT_GRAY)

# ═══════════════════════════════════════════════════════════════
# SLIDE 9 — Advanced Capabilities (Commander)
# ═══════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(slide, DARK_BG)
accent_bar(slide, Inches(0), Inches(0), prs.slide_width, Inches(0.06), ACCENT_GOLD)
add_textbox(slide, Inches(0.8), Inches(0.4), Inches(11), Inches(0.7),
            "Advanced Capabilities", font_size=32, bold=True, color=WHITE)

capabilities = [
    ("\U0001F5A5\uFE0F  Computer-Using Agents",
     "Automate apps & websites with virtual\nmouse/keyboard. Secure credentials\nvia Azure Key Vault."),
    ("\U0001F4BB  Code Interpreter",
     "Python sandbox for data analysis,\nchart generation, forecasting,\nand file creation."),
    ("\U0001F3A4  Voice-Enabled Agents",
     "IVR phone handling, speech & DTMF\ninput, SSML voice customization,\ncall transfer & routing."),
    ("\U0001F30D  Localization",
     "Multi-language support with automatic\ndetection, JSON/ResX translation,\nand regional formatting."),
    ("\U0001F9E0  Azure AI & BYOM",
     "Azure AI Search, AI Foundry,\nbring-your-own fine-tuned models,\nand enterprise data integration."),
    ("\U0001F91D  Handoff to Humans",
     "Seamless escalation with context\npreservation. Integrates with\nDynamics 365, ServiceNow & more."),
]

cw = Inches(3.7)
ch = Inches(2.4)
cols = 3
rows = 2

for i, (title, desc) in enumerate(capabilities):
    col = i % cols
    row = i // cols
    left = Inches(0.6) + col * (cw + Inches(0.3))
    top = Inches(1.5) + row * (ch + Inches(0.3))
    add_shape_rect(slide, left, top, cw, ch, CARD_BG, 0.04)
    accent_bar(slide, left, top, cw, Inches(0.05), ACCENT_GOLD)
    add_textbox(slide, left + Inches(0.2), top + Inches(0.15), cw - Inches(0.4), Inches(0.5),
                title, font_size=18, bold=True, color=ACCENT_GOLD)
    add_textbox(slide, left + Inches(0.2), top + Inches(0.7), cw - Inches(0.4), Inches(1.5),
                desc, font_size=14, color=LIGHT_GRAY)

# ═══════════════════════════════════════════════════════════════
# SLIDE 10 — Governance, Security & Deployment
# ═══════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(slide, DARK_BG)
accent_bar(slide, Inches(0), Inches(0), prs.slide_width, Inches(0.06), ACCENT_GOLD)
add_textbox(slide, Inches(0.8), Inches(0.4), Inches(11), Inches(0.7),
            "Governance, Security & Deployment", font_size=32, bold=True, color=WHITE)

left_x = Inches(0.8)
mid_x = Inches(4.7)
right_x = Inches(8.6)
cw = Inches(3.6)
ch = Inches(5.0)

# Governance
add_shape_rect(slide, left_x, Inches(1.5), cw, ch, CARD_BG, 0.04)
accent_bar(slide, left_x, Inches(1.5), cw, Inches(0.05), ACCENT_GOLD)
add_textbox(slide, left_x + Inches(0.2), Inches(1.7), cw - Inches(0.4), Inches(0.5),
            "\U0001F6E1\uFE0F  Governance", font_size=20, bold=True, color=ACCENT_GOLD)
add_bullet_slide_content(slide, left_x + Inches(0.2), Inches(2.4), cw - Inches(0.4), Inches(3.5),
    ["\u2022  SSO with Azure Entra ID",
     "\u2022  Manual auth for API access",
     "\u2022  DLP policies for data protection",
     "\u2022  Prevent anonymous agent access",
     "\u2022  Multi-channel security controls"],
    font_size=14, color=LIGHT_GRAY)

# Testing & Monitoring
add_shape_rect(slide, mid_x, Inches(1.5), cw, ch, CARD_BG, 0.04)
accent_bar(slide, mid_x, Inches(1.5), cw, Inches(0.05), ACCENT_GOLD)
add_textbox(slide, mid_x + Inches(0.2), Inches(1.7), cw - Inches(0.4), Inches(0.5),
            "\U0001F50D  Test & Monitor", font_size=20, bold=True, color=ACCENT_GOLD)
add_bullet_slide_content(slide, mid_x + Inches(0.2), Inches(2.4), cw - Inches(0.4), Inches(3.5),
    ["\u2022  Real-time Activity maps",
     "\u2022  Agent evaluation framework",
     "\u2022  Automated test sets & profiles",
     "\u2022  Application Insights telemetry",
     "\u2022  Power BI analytics dashboards"],
    font_size=14, color=LIGHT_GRAY)

# Deployment
add_shape_rect(slide, right_x, Inches(1.5), cw, ch, CARD_BG, 0.04)
accent_bar(slide, right_x, Inches(1.5), cw, Inches(0.05), ACCENT_GOLD)
add_textbox(slide, right_x + Inches(0.2), Inches(1.7), cw - Inches(0.4), Inches(0.5),
            "\U0001F680  Deploy", font_size=20, bold=True, color=ACCENT_GOLD)
add_bullet_slide_content(slide, right_x + Inches(0.2), Inches(2.4), cw - Inches(0.4), Inches(3.5),
    ["\u2022  Solutions (managed & unmanaged)",
     "\u2022  Environment strategy: dev/test/prod",
     "\u2022  Power Platform Pipelines",
     "\u2022  OBO authentication & sharing roles",
     "\u2022  Automated ALM at enterprise scale"],
    font_size=14, color=LIGHT_GRAY)

# ═══════════════════════════════════════════════════════════════
# SLIDE 11 — Model Selection & Intelligence
# ═══════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(slide, DARK_BG)
accent_bar(slide, Inches(0), Inches(0), prs.slide_width, Inches(0.06), ACCENT_BLUE)
add_textbox(slide, Inches(0.8), Inches(0.4), Inches(11), Inches(0.7),
            "Model Selection & Intelligence", font_size=32, bold=True, color=WHITE)

add_textbox(slide, Inches(0.8), Inches(1.3), Inches(11), Inches(0.5),
            "Choose the right AI model for each agent's use case",
            font_size=18, color=LIGHT_GRAY)

models = [
    ("Deep Models", "Complex reasoning, multi-step analysis.\nHigher latency, higher cost.\ne.g. GPT-5, Claude Opus"),
    ("Auto (Balanced)", "Platform selects the best model\nautomatically based on task.\nRecommended default."),
    ("General Models", "Fast responses, lower cost.\nGreat for simple Q&A and routing.\ne.g. GPT-4.1, Claude Sonnet"),
]

mw = Inches(3.6)
mh = Inches(2.6)
total = 3 * mw + 2 * Inches(0.4)
sx = (prs.slide_width - total) // 2

for i, (title, desc) in enumerate(models):
    left = sx + i * (mw + Inches(0.4))
    top = Inches(2.2)
    add_shape_rect(slide, left, top, mw, mh, CARD_BG, 0.05)
    accent_bar(slide, left, top, mw, Inches(0.05), ACCENT_BLUE)
    add_textbox(slide, left + Inches(0.3), top + Inches(0.2), mw - Inches(0.6), Inches(0.5),
                title, font_size=20, bold=True, color=ACCENT_BLUE, alignment=PP_ALIGN.CENTER)
    add_textbox(slide, left + Inches(0.3), top + Inches(0.85), mw - Inches(0.6), Inches(1.5),
                desc, font_size=14, color=LIGHT_GRAY, alignment=PP_ALIGN.CENTER)

add_textbox(slide, Inches(0.8), Inches(5.2), Inches(11), Inches(0.5),
            "Key Considerations", font_size=22, bold=True, color=WHITE)
add_bullet_slide_content(slide, Inches(0.8), Inches(5.8), Inches(11), Inches(1.2),
    ["\u2022  Latency vs. quality trade-offs per use case",
     "\u2022  Multimodal prompts for document & image analysis (PDFs, resumes, forms)",
     "\u2022  Dataverse grounding injects live business data into model context",
     "\u2022  Temperature settings control response consistency vs. creativity"],
    font_size=15, color=LIGHT_GRAY)

# ═══════════════════════════════════════════════════════════════
# SLIDE 12 — Human-in-the-Loop & Feedback
# ═══════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(slide, DARK_BG)
accent_bar(slide, Inches(0), Inches(0), prs.slide_width, Inches(0.06), ACCENT_GOLD)
add_textbox(slide, Inches(0.8), Inches(0.4), Inches(11), Inches(0.7),
            "Human-in-the-Loop & Continuous Improvement", font_size=32, bold=True, color=WHITE)

left_x = Inches(0.8)
right_x = Inches(7.0)
cw = Inches(5.6)
ch = Inches(4.8)

# HITL
add_shape_rect(slide, left_x, Inches(1.5), cw, ch, CARD_BG, 0.04)
accent_bar(slide, left_x, Inches(1.5), cw, Inches(0.05), ACCENT_GOLD)
add_textbox(slide, left_x + Inches(0.3), Inches(1.7), cw - Inches(0.6), Inches(0.5),
            "Human-in-the-Loop Approvals", font_size=20, bold=True, color=ACCENT_GOLD)
add_bullet_slide_content(slide, left_x + Inches(0.3), Inches(2.4), cw - Inches(0.6), Inches(3.5),
    ["\u2022  Multi-stage approval workflows",
     "\u2022  Mix AI and human decision stages",
     "\u2022  Dynamic routing with conditions",
     "\u2022  Request for Information (RFI) actions",
     "\u2022  Approvals center for reviewers",
     "\u2022  Handoff to live agents (Dynamics 365,\n   ServiceNow, Salesforce, LivePerson)"],
    font_size=14, color=LIGHT_GRAY)

# Feedback
add_shape_rect(slide, right_x, Inches(1.5), cw, ch, CARD_BG, 0.04)
accent_bar(slide, right_x, Inches(1.5), cw, Inches(0.05), ACCENT_GOLD)
add_textbox(slide, right_x + Inches(0.3), Inches(1.7), cw - Inches(0.6), Inches(0.5),
            "User Feedback & Analytics", font_size=20, bold=True, color=ACCENT_GOLD)
add_bullet_slide_content(slide, right_x + Inches(0.3), Inches(2.4), cw - Inches(0.6), Inches(3.5),
    ["\u2022  Built-in thumbs-up/down reactions",
     "\u2022  Custom Adaptive Card feedback forms",
     "\u2022  CSAT ratings and satisfaction scoring",
     "\u2022  Analytics dashboard for trends",
     "\u2022  Azure Application Insights telemetry",
     "\u2022  Data-driven continuous improvement"],
    font_size=14, color=LIGHT_GRAY)

# ═══════════════════════════════════════════════════════════════
# SLIDE 13 — Publishing & Licensing
# ═══════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(slide, DARK_BG)
accent_bar(slide, Inches(0), Inches(0), prs.slide_width, Inches(0.06), ACCENT_GREEN)
add_textbox(slide, Inches(0.8), Inches(0.4), Inches(11), Inches(0.7),
            "Publishing & Licensing", font_size=32, bold=True, color=WHITE)

left_x = Inches(0.8)
right_x = Inches(7.0)
cw = Inches(5.6)
ch = Inches(4.8)

add_shape_rect(slide, left_x, Inches(1.5), cw, ch, CARD_BG, 0.04)
accent_bar(slide, left_x, Inches(1.5), cw, Inches(0.05), ACCENT_GREEN)
add_textbox(slide, left_x + Inches(0.3), Inches(1.7), cw - Inches(0.6), Inches(0.5),
            "Multi-Channel Publishing", font_size=20, bold=True, color=ACCENT_GREEN)
add_bullet_slide_content(slide, left_x + Inches(0.3), Inches(2.4), cw - Inches(0.6), Inches(3.5),
    ["\u2022  Microsoft Teams",
     "\u2022  Microsoft 365 Copilot",
     "\u2022  Web & SharePoint embed",
     "\u2022  Mobile channels",
     "\u2022  Phone / IVR (voice-enabled)",
     "\u2022  Channel-specific capabilities"],
    font_size=14, color=LIGHT_GRAY)

add_shape_rect(slide, right_x, Inches(1.5), cw, ch, CARD_BG, 0.04)
accent_bar(slide, right_x, Inches(1.5), cw, Inches(0.05), ACCENT_GREEN)
add_textbox(slide, right_x + Inches(0.3), Inches(1.7), cw - Inches(0.6), Inches(0.5),
            "Copilot Credits & Licensing", font_size=20, bold=True, color=ACCENT_GREEN)
add_bullet_slide_content(slide, right_x + Inches(0.3), Inches(2.4), cw - Inches(0.6), Inches(3.5),
    ["\u2022  Copilot Credits = universal usage metric",
     "\u2022  Pay-as-you-go billing option",
     "\u2022  Monthly Capacity Packs (subscription)",
     "\u2022  Annual Pre-Purchase Plans",
     "\u2022  M365 Copilot license benefits included",
     "\u2022  Fair-use limits & cost management"],
    font_size=14, color=LIGHT_GRAY)

# ═══════════════════════════════════════════════════════════════
# SLIDE 14 — Key Takeaways
# ═══════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(slide, DARK_BG)
accent_bar(slide, Inches(0), Inches(0), prs.slide_width, Inches(0.06), ACCENT_PURPLE)
add_textbox(slide, Inches(0.8), Inches(0.4), Inches(11), Inches(0.7),
            "Key Takeaways", font_size=32, bold=True, color=WHITE)

takeaways = [
    ("Copilot Studio is the platform for building enterprise AI agents — from simple chatbots to\n"
     "autonomous multi-agent systems that integrate across the entire Microsoft ecosystem."),
    ("Four building blocks — Knowledge, Tools, Topics, Instructions — combine to create agents\n"
     "that reason, act, and learn from enterprise data."),
    ("Multi-agent architectures (Hub & Spoke, Pipeline, Collaborative) let you decompose complex\n"
     "workflows into specialized, manageable agents."),
    ("Responsible AI is baked in — content moderation, safety guardrails, transparency disclosures,\n"
     "and human-in-the-loop approvals keep agents safe and accountable."),
    ("MCP provides a universal integration standard connecting agents to 1,400+ connectors,\n"
     "Microsoft 365 services, and custom APIs."),
    ("Enterprise-grade governance — SSO, DLP, ALM pipelines, and multi-environment deployment\n"
     "take agents from prototype to production at scale."),
]

for i, text in enumerate(takeaways):
    top = Inches(1.4) + i * Inches(0.95)
    accent_bar(slide, Inches(0.8), top + Inches(0.05), Inches(0.08), Inches(0.6), ACCENT_PURPLE)
    add_textbox(slide, Inches(1.15), top, Inches(11.3), Inches(0.85),
                text, font_size=15, color=LIGHT_GRAY)

# ═══════════════════════════════════════════════════════════════
# SLIDE 15 — Get Started
# ═══════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(slide, DARK_BG)
accent_bar(slide, Inches(0), Inches(0), prs.slide_width, Inches(0.06), ACCENT_BLUE)
add_textbox(slide, Inches(1), Inches(2.0), Inches(11), Inches(1.0),
            "Start Your Mission", font_size=44, bold=True, color=WHITE,
            alignment=PP_ALIGN.CENTER)
add_textbox(slide, Inches(1), Inches(3.3), Inches(11), Inches(0.8),
            "https://aka.ms/agent-academy", font_size=28, color=ACCENT_BLUE,
            alignment=PP_ALIGN.CENTER, bold=True)
add_textbox(slide, Inches(1), Inches(4.5), Inches(11), Inches(1.0),
            "Recruit  \u2192  Operative  \u2192  Commander",
            font_size=22, color=LIGHT_GRAY, alignment=PP_ALIGN.CENTER)
accent_bar(slide, Inches(0), Inches(7.44), prs.slide_width, Inches(0.06), ACCENT_BLUE)

# ── Save ───────────────────────────────────────────────────────
output_path = r"c:\repos\agent-academy\Copilot_Studio_Agent_Academy.pptx"
prs.save(output_path)
print(f"Presentation saved to {output_path}")
