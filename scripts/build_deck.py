"""Generate the 'AI Tools Across the PM Lifecycle' training deck."""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn

# ---------- palette ----------
NAVY = RGBColor(0x14, 0x1F, 0x38)
NAVY_LIGHT = RGBColor(0x24, 0x33, 0x55)
TEAL = RGBColor(0x2E, 0xC4, 0xB6)
ORANGE = RGBColor(0xFF, 0x9F, 0x1C)
INK = RGBColor(0x1F, 0x29, 0x37)
SLATE = RGBColor(0x5B, 0x66, 0x77)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
CARD_BG = RGBColor(0xF4, 0xF6, 0xF9)
LINE = RGBColor(0xDD, 0xE3, 0xEA)

FONT = "Calibri"

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)

prs = Presentation()
prs.slide_width = SLIDE_W
prs.slide_height = SLIDE_H
BLANK = prs.slide_layouts[6]


def add_slide():
    return prs.slides.add_slide(BLANK)


def fill_bg(slide, color):
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = color


def add_rect(slide, x, y, w, h, color, line=False):
    shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, w, h)
    shp.fill.solid()
    shp.fill.fore_color.rgb = color
    if line:
        shp.line.color.rgb = LINE
        shp.line.width = Pt(0.75)
    else:
        shp.line.fill.background()
    shp.shadow.inherit = False
    return shp


def add_text(slide, x, y, w, h, text, size, color, bold=False, italic=False,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, font=FONT, line_spacing=1.0):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = align
    p.line_spacing = line_spacing
    run = p.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.name = font
    run.font.color.rgb = color
    return tb


def add_multiline(slide, x, y, w, h, items, size, color, bold=False,
                   align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, font=FONT,
                   space_after=6, line_spacing=1.1, bullet=False):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(space_after)
        p.line_spacing = line_spacing
        prefix = "•  " if bullet else ""
        run = p.add_run()
        run.text = prefix + item
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.name = font
        run.font.color.rgb = color
    return tb


def add_page_number(slide, n, total, dark=False):
    color = WHITE if dark else SLATE
    add_text(slide, SLIDE_W - Inches(1.3), SLIDE_H - Inches(0.5), Inches(1.0), Inches(0.35),
              f"{n} / {total}", 11, color, align=PP_ALIGN.RIGHT)


def add_kicker(slide, x, y, text, color=TEAL):
    add_text(slide, x, y, Inches(6), Inches(0.35), text.upper(), 13, color, bold=True)


TOTAL_SLIDES = 27
counter = {"n": 0}


def next_n():
    counter["n"] += 1
    return counter["n"]


# ---------- 1. TITLE ----------
s = add_slide()
fill_bg(s, NAVY)
add_rect(s, 0, Inches(6.55), SLIDE_W, Inches(0.05), TEAL)
add_text(s, Inches(0.9), Inches(2.55), Inches(11.5), Inches(0.4), "PRODUCT MANAGEMENT COURSE", 16, TEAL, bold=True)
add_text(s, Inches(0.9), Inches(3.0), Inches(11.5), Inches(1.6), "AI Tools Across the PM Lifecycle", 44, WHITE, bold=True)
add_text(s, Inches(0.9), Inches(4.15), Inches(11.0), Inches(0.8),
          "Final Tool Set — from foundations to connectors to autonomous builders", 20, RGBColor(0xC7, 0xCF, 0xDB))
add_page_number(s, next_n(), TOTAL_SLIDES, dark=True)

# ---------- 2. AGENDA ----------
s = add_slide()
fill_bg(s, WHITE)
add_rect(s, 0, 0, Inches(0.18), SLIDE_H, TEAL)
add_kicker(s, Inches(0.9), Inches(0.55), "Agenda")
add_text(s, Inches(0.9), Inches(0.9), Inches(11), Inches(0.7), "What we'll cover", 32, INK, bold=True)

agenda = [
    ("Module 0", "Foundations", "Claude · Perplexity · Miro"),
    ("Module 0.5", "MCP Connectors", "Atlassian · Rovo · Figma · GitHub"),
    ("Module 0.75", "Builder Layer", "Cursor · VS Code · Copilot · Claude Code · Vercel"),
    ("Phases 1–7", "Phase-by-Phase Application", "Discover → Define → Design → Deliver → Drive → Measure → Retire"),
    ("Teaching Note", "Cursor vs. Claude Code", "Choosing the right build tool for the moment"),
]
y = Inches(1.95)
for tag, title, sub in agenda:
    add_rect(s, Inches(0.9), y, Inches(1.9), Inches(0.85), CARD_BG)
    add_text(s, Inches(0.9), y, Inches(1.9), Inches(0.85), tag, 14, NAVY, bold=True,
              align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    add_text(s, Inches(3.0), y + Inches(0.05), Inches(9.2), Inches(0.4), title, 19, INK, bold=True)
    add_text(s, Inches(3.0), y + Inches(0.45), Inches(9.2), Inches(0.4), sub, 14, SLATE)
    y += Inches(1.0)
add_page_number(s, next_n(), TOTAL_SLIDES)


# ---------- SECTION DIVIDER ----------
def section_slide(module_tag, title, subtitle):
    s = add_slide()
    fill_bg(s, NAVY)
    add_rect(s, Inches(0.9), Inches(3.0), Inches(0.9), Inches(0.06), ORANGE)
    add_text(s, Inches(0.9), Inches(2.35), Inches(10), Inches(0.5), module_tag.upper(), 18, TEAL, bold=True)
    add_text(s, Inches(0.9), Inches(3.15), Inches(11.2), Inches(1.3), title, 40, WHITE, bold=True)
    add_text(s, Inches(0.9), Inches(4.35), Inches(10.5), Inches(0.7), subtitle, 18, RGBColor(0xC7, 0xCF, 0xDB))
    add_page_number(s, next_n(), TOTAL_SLIDES, dark=True)
    return s


# ---------- TOOL SLIDE ----------
def tool_slide(module_tag, name, tagline, description, example):
    s = add_slide()
    fill_bg(s, WHITE)
    add_rect(s, 0, 0, Inches(0.18), SLIDE_H, TEAL)
    add_kicker(s, Inches(0.9), Inches(0.55), module_tag)
    add_text(s, Inches(0.9), Inches(0.9), Inches(11), Inches(0.75), name, 36, INK, bold=True)
    add_text(s, Inches(0.9), Inches(1.65), Inches(11.2), Inches(0.5), tagline, 18, TEAL, bold=True)

    add_rect(s, Inches(0.9), Inches(2.35), Inches(11.55), Inches(2.35), CARD_BG)
    add_text(s, Inches(1.2), Inches(2.6), Inches(11.0), Inches(1.9), description, 16.5, INK, line_spacing=1.25)

    add_rect(s, Inches(0.9), Inches(5.05), Inches(0.06), Inches(1.55), ORANGE)
    add_text(s, Inches(1.15), Inches(5.05), Inches(2.5), Inches(0.35), "EXAMPLE", 12, ORANGE, bold=True)
    add_text(s, Inches(1.15), Inches(5.45), Inches(10.9), Inches(1.15), example, 16, SLATE, italic=True, line_spacing=1.2)

    add_page_number(s, next_n(), TOTAL_SLIDES)
    return s


# ---------- PHASE SLIDE ----------
def phase_slide(phase_no, phase_name, tools, example=None):
    s = add_slide()
    fill_bg(s, WHITE)
    add_rect(s, 0, 0, Inches(0.18), SLIDE_H, ORANGE)
    add_kicker(s, Inches(0.9), Inches(0.5), f"Phase {phase_no}", color=ORANGE)
    add_text(s, Inches(0.9), Inches(0.85), Inches(11), Inches(0.75), phase_name, 34, INK, bold=True)

    top_y = Inches(1.75)
    max_bottom = Inches(6.85) - (Inches(1.05) if example else Inches(0))

    two_col = len(tools) > 4
    n_cols = 2 if two_col else 1
    n_rows = (len(tools) + n_cols - 1) // n_cols
    row_h_cap = Inches(1.0) if two_col else Inches(1.3)
    row_h = min(row_h_cap, Emu(int((max_bottom - top_y) / n_rows)))
    card_gap = Inches(0.12)
    col_w = Inches(5.7) if two_col else Inches(10.55)
    name_w = Inches(1.85) if two_col else Inches(2.6)
    desc_w = col_w - name_w - Inches(0.15)
    name_size = 13.5 if two_col else 16
    desc_size = 12.5 if two_col else 14.5

    for idx, (tool_name, tool_desc) in enumerate(tools):
        col = idx // n_rows if two_col else 0
        row = idx % n_rows if two_col else idx
        x = Inches(0.9) + col * (col_w + Inches(0.2))
        y = top_y + row * row_h
        h = row_h - card_gap
        add_rect(s, x, y, name_w, h, NAVY)
        add_text(s, x, y, name_w, h, tool_name, name_size, WHITE, bold=True,
                  align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        add_text(s, x + name_w + Inches(0.15), y, desc_w, h, tool_desc, desc_size, INK,
                  anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.1)

    if example:
        ey = top_y + n_rows * row_h + Inches(0.25)
        add_rect(s, Inches(0.9), ey, Inches(11.55), Inches(0.9), CARD_BG)
        add_text(s, Inches(1.15), ey + Inches(0.08), Inches(2.0), Inches(0.3), "EXAMPLE", 11, ORANGE, bold=True)
        add_text(s, Inches(1.15), ey + Inches(0.38), Inches(11.0), Inches(0.48), example, 13.5, SLATE, italic=True)

    add_page_number(s, next_n(), TOTAL_SLIDES)
    return s


# ================= MODULE 0 =================
section_slide("Module 0", "Foundations", "The general-purpose thinking and research layer every PM starts with")

tool_slide(
    "Module 0 · Foundations", "Claude",
    "General-purpose AI assistant for drafting and reasoning",
    "A general-purpose AI assistant that drafts, rewrites, and restructures text on demand, while reasoning "
    "through trade-offs rather than producing surface-level output. It can hold persistent context across an "
    "entire project via Claude Projects, so you're not re-explaining your product every session.",
    "“Here are 5 customer complaints — group them into themes and suggest which to tackle first.”",
)

tool_slide(
    "Module 0 · Foundations", "Perplexity",
    "Cited web research, synthesized across sources",
    "Searches the web and returns answers with cited sources, synthesizing findings across multiple pages "
    "instead of returning a single link. It's built for answering specific, current questions quickly, which "
    "matters most for market or competitive research that changes fast.",
    "“What are 3 competitors doing with AI onboarding right now, with sources?”",
)

tool_slide(
    "Module 0 · Foundations", "Miro",
    "Visual collaboration, now with AI clustering built in",
    "A visual collaboration board with AI built in, clustering sticky notes and feedback by theme automatically "
    "and generating diagrams, journey maps, or briefs directly from board content. It keeps a whole team working "
    "together in real time on one shared canvas, rather than one person prompting alone.",
    "Paste 30 workshop stickies, ask Miro AI to cluster them by topic.",
)

# ================= MODULE 0.5 =================
section_slide("Module 0.5", "MCP Connectors", "Wiring an assistant directly into the systems where PM work already lives")

tool_slide(
    "Module 0.5 · MCP Connectors", "Atlassian",
    "The platform: Jira + Confluence",
    "The platform itself — Jira for tickets and delivery tracking, Confluence for documentation — which becomes "
    "far more useful once connected to an AI assistant via MCP. On its own it's where the PM's work lives; "
    "connected, it becomes something an assistant can read from and write to directly.",
    "Opening Jira to check the status of 15 tickets before a standup.",
)

tool_slide(
    "Module 0.5 · MCP Connectors", "Rovo",
    "Atlassian's MCP connector",
    "Gives Claude direct read/write access to Jira and Confluence, so it can create or update tickets, edit "
    "pages, and search across both systems in plain language, without manual copy-pasting between tabs. This "
    "turns Claude from something that talks about your work into something that can act on it directly.",
    "“Show me all critical bugs in EPMCDMETST and summarize them.”",
)

tool_slide(
    "Module 0.5 · MCP Connectors", "Figma",
    "Design tool with AI generation, connected via MCP",
    "A design tool with AI features that generate layout and component variations quickly, speeding up "
    "first-draft visual design while staying consistent with the existing design system. Connected via MCP, "
    "its file contents can also be read directly into a Claude conversation or coding session.",
    "“Generate 3 layout variations for this settings page.”",
)

tool_slide(
    "Module 0.5 · MCP Connectors", "GitHub",
    "Version-controlled source of truth, connected via MCP",
    "Stores code with full version history, giving a shareable source of truth for anything built and creating "
    "a natural handoff point if engineering later picks up a validated prototype. Connected via MCP, Claude can "
    "read repos and check pull request status directly.",
    "“Check if PR #482 has been merged and tell me what changed.”",
)

# ================= MODULE 0.75 =================
section_slide("Module 0.75", "Builder Layer", "From reading code to shipping a live, shareable prototype")

tool_slide(
    "Module 0.75 · Builder Layer", "Cursor",
    "AI-native code editor for interactive building",
    "An AI-native code editor that writes and edits real, working code from plain-language instructions, "
    "understanding and modifying an entire existing codebase rather than isolated snippets. It lets a PM build "
    "or adjust a working prototype directly, without needing an engineer in the loop for early validation.",
    "“Add a dark mode toggle to this app.”",
)

tool_slide(
    "Module 0.75 · Builder Layer", "VS Code",
    "The familiar editor engineering teams standardize on",
    "A widely-used, familiar coding environment that serves as the base editor most engineering teams already "
    "standardize on, making it a low-friction entry point for a PM dipping into code-level work. On its own it's "
    "just an editor — its AI capability comes from an extension like Copilot.",
    "Opening a repo in VS Code to look at a file an engineer referenced in a ticket.",
)

tool_slide(
    "Module 0.75 · Builder Layer", "Copilot",
    "Inline AI assistance, typically inside VS Code",
    "An AI coding assistant, typically used as a VS Code extension, that explains unfamiliar code in plain "
    "language and suggests inline edits without leaving the editor. It's a lower-friction way for a PM to get "
    "comfortable reading and lightly editing code.",
    "Ask Copilot to explain what a confusing function does while reviewing a teammate's PR.",
)

tool_slide(
    "Module 0.75 · Builder Layer", "Claude Code",
    "Autonomous, terminal-based coding agent",
    "An autonomous, terminal-based coding agent that can plan and execute multi-step tasks end-to-end — reading "
    "a whole folder of files, writing code across multiple files, running tests, and fixing its own errors "
    "without step-by-step hand-holding. Unlike Cursor's more interactive editing loop, it's built to be given a "
    "goal and left to work through it, making it well suited to bigger, more autonomous builds.",
    "“Build a working prototype of a 3-step signup flow with email verification, and set up the project "
    "structure from scratch.”",
)

tool_slide(
    "Module 0.75 · Builder Layer", "Vercel",
    "Automatic deployment, straight from GitHub",
    "Automatically deploys code on every GitHub push, producing a live, shareable URL without any manual hosting "
    "or infrastructure setup. This turns a finished prototype into something real users can open in a browser "
    "within minutes of the code being written.",
    "A repo deploys to signup-flow-prototype.vercel.app, ready to send to early test users.",
)

# ================= PHASE-BY-PHASE =================
section_slide("Phases 1–7", "Phase-by-Phase Application", "Mapping the full toolkit onto the product lifecycle a PM already runs")

phase_slide(1, "Discover", [
    ("Perplexity", "Cited competitive and market research"),
    ("Miro", "Clustering discovery notes and running live workshops"),
    ("Rovo", "Pulling existing Jira/Confluence context into a discovery summary"),
])

phase_slide(2, "Define", [
    ("Claude", "Drafting the PRD, tightening language"),
    ("Rovo", "Creating the Confluence PRD page directly, carrying over discovery context"),
], example="“Draft a PRD for CSV export, then create it as a Confluence page in the Product space.”")

phase_slide(3, "Design", [
    ("Figma", "Layout and component generation"),
    ("Miro", "Journey maps, sketches turned into prototypes"),
    ("Cursor", "Quick, interactive prototype building with a human iterating alongside it"),
    ("Claude Code", "Larger, more autonomous builds started from a project description"),
    ("Copilot", "Lightweight code understanding/edits inside VS Code"),
    ("GitHub", "Storing and versioning the prototype code"),
    ("Vercel", "Deploying it to a live, shareable link for early user testing"),
], example="Claude Code scaffolds a full signup-flow app from a description → pushed to GitHub → "
           "auto-deployed on Vercel → link shared with 5 test users same day.")

phase_slide(4, "Deliver", [
    ("Rovo", "Bulk ticket updates, status checks in plain language"),
    ("GitHub", "Checking PR status, linking commits to tickets"),
    ("Cursor / VS Code / Copilot", "PM making small config changes directly"),
], example="“Move all tickets tagged 'ready for QA' to the 'In Testing' column.”")

phase_slide(5, "Drive", [
    ("Claude", "Writing release notes and launch comms"),
    ("Miro", "Turning retro stickies into a categorized summary"),
    ("Rovo", "Status summary of release-related tickets"),
], example="“Summarize the status of all tickets linked to the v2.3 release.”")

phase_slide(6, "Measure", [
    ("Claude", "Interpreting exported analytics/dashboard data and summarizing how the launch is performing"),
    ("Perplexity", "Benchmarking launch metrics against publicly reported industry or competitor numbers"),
    ("Rovo", "Turning monitoring findings into tracked Jira follow-ups; ticket volume on a release as a stability signal"),
], example="“Here's a CSV export of week-1 signup and activation numbers — tell me what's trending well and what "
           "needs attention.”")

phase_slide(7, "Retire", [
    ("Claude", "Writing deprecation/migration communications"),
    ("Rovo", "Closing related tickets and linking documentation"),
], example="“Close all tickets related to the legacy reporting tool and link the deprecation notice.”")

# ================= TEACHING NOTE =================
s = add_slide()
fill_bg(s, WHITE)
add_rect(s, 0, 0, Inches(0.18), SLIDE_H, TEAL)
add_kicker(s, Inches(0.9), Inches(0.55), "Teaching Note")
add_text(s, Inches(0.9), Inches(0.9), Inches(11.3), Inches(0.9),
          "Cursor vs. Claude Code", 32, INK, bold=True)
add_text(s, Inches(0.9), Inches(1.65), Inches(11.3), Inches(0.5),
          "Worth calling out explicitly — the two look similar to a non-technical audience.", 15, SLATE, italic=True)

col_w = Inches(5.6)
col_h = Inches(3.9)
y0 = Inches(2.35)
add_rect(s, Inches(0.9), y0, col_w, col_h, CARD_BG)
add_rect(s, Inches(0.9), y0, col_w, Inches(0.08), TEAL)
add_text(s, Inches(1.2), y0 + Inches(0.3), col_w - Inches(0.6), Inches(0.5), "Cursor", 22, NAVY, bold=True)
add_text(s, Inches(1.2), y0 + Inches(0.95), col_w - Inches(0.6), Inches(2.7),
          "For staying in the loop — watching and steering code changes as they happen inside an editor.\n\n"
          "Best for: quick tweaks, interactive iteration with a human driving.",
          16, INK, line_spacing=1.25)

x1 = Inches(6.85)
add_rect(s, x1, y0, col_w, col_h, CARD_BG)
add_rect(s, x1, y0, col_w, Inches(0.08), ORANGE)
add_text(s, x1 + Inches(0.3), y0 + Inches(0.3), col_w - Inches(0.6), Inches(0.5), "Claude Code", 22, NAVY, bold=True)
add_text(s, x1 + Inches(0.3), y0 + Inches(0.95), col_w - Inches(0.6), Inches(2.7),
          "For handing off a bigger task and letting it run more independently, checking in at the end rather "
          "than every step.\n\nBest for: bigger scaffolding work, autonomous end-to-end builds.",
          16, INK, line_spacing=1.25)

add_text(s, Inches(0.9), Inches(6.55), Inches(11.3), Inches(0.5),
          "Both matter — for different situations.", 16, SLATE, italic=True, align=PP_ALIGN.CENTER)
add_page_number(s, next_n(), TOTAL_SLIDES)

# ================= CLOSING =================
s = add_slide()
fill_bg(s, NAVY)
add_rect(s, Inches(0.9), Inches(2.65), Inches(0.9), Inches(0.06), TEAL)
add_text(s, Inches(0.9), Inches(2.9), Inches(11.2), Inches(0.9), "One toolkit, every phase", 34, WHITE, bold=True)
add_text(s, Inches(0.9), Inches(3.75), Inches(11.0), Inches(1.2),
          "Foundations for thinking, connectors for acting on real systems, and a builder layer for turning "
          "ideas into shareable prototypes — mapped across Discover, Define, Design, Deliver, Drive, and Retire.",
          17, RGBColor(0xC7, 0xCF, 0xDB), line_spacing=1.3)
add_page_number(s, next_n(), TOTAL_SLIDES, dark=True)

out_path = "decks/AI_Tools_PM_Lifecycle.pptx"
prs.save(out_path)
print(f"Saved {out_path} with {len(prs.slides.slides if hasattr(prs.slides,'slides') else prs.slides)} slides")
