"""Generate the Georgian-language version of the 'AI Tools Across the PM Lifecycle' deck."""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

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

# Sylfaen ships with Windows/Office and has full Georgian (Mkhedruli) + Latin coverage,
# unlike Calibri which lacks Georgian glyphs.
FONT = "Sylfaen"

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


def add_page_number(slide, n, total, dark=False):
    color = WHITE if dark else SLATE
    add_text(slide, SLIDE_W - Inches(1.3), SLIDE_H - Inches(0.5), Inches(1.0), Inches(0.35),
              f"{n} / {total}", 11, color, align=PP_ALIGN.RIGHT)


def add_kicker(slide, x, y, text, color=TEAL):
    # Georgian has no letter-case distinction; the Mtavruli "capitals" Unicode block
    # (what str.upper() would produce) isn't reliably covered by Sylfaen, so keep as-is.
    add_text(slide, x, y, Inches(6), Inches(0.35), text, 13, color, bold=True)


TOTAL_SLIDES = 27
counter = {"n": 0}


def next_n():
    counter["n"] += 1
    return counter["n"]


# ---------- 1. TITLE ----------
s = add_slide()
fill_bg(s, NAVY)
add_rect(s, 0, Inches(6.55), SLIDE_W, Inches(0.05), TEAL)
add_text(s, Inches(0.9), Inches(2.3), Inches(11.5), Inches(0.4), "პროდუქტის მენეჯმენტის კურსი", 16, TEAL, bold=True)
add_text(s, Inches(0.9), Inches(2.75), Inches(11.6), Inches(1.5),
          "AI ინსტრუმენტები პროდუქტის მენეჯმენტის\nსასიცოცხლო ციკლში", 32, WHITE, bold=True, line_spacing=1.2)
add_text(s, Inches(0.9), Inches(4.5), Inches(11.0), Inches(0.9),
          "საბოლოო ხელსაწყოების ნაკრები — საფუძვლებიდან კონექტორებამდე და ავტონომიურ შემქმნელებამდე",
          18, RGBColor(0xC7, 0xCF, 0xDB), line_spacing=1.2)
add_page_number(s, next_n(), TOTAL_SLIDES, dark=True)

# ---------- 2. AGENDA ----------
s = add_slide()
fill_bg(s, WHITE)
add_rect(s, 0, 0, Inches(0.18), SLIDE_H, TEAL)
add_kicker(s, Inches(0.9), Inches(0.55), "დღის წესრიგი")
add_text(s, Inches(0.9), Inches(0.9), Inches(11), Inches(0.7), "რას განვიხილავთ", 30, INK, bold=True)

agenda = [
    ("მოდული 0", "საფუძვლები", "Claude · Perplexity · Miro"),
    ("მოდული 0.5", "MCP კონექტორები", "Atlassian · Rovo · Figma · GitHub"),
    ("მოდული 0.75", "შემქმნელი ფენა", "Cursor · VS Code · Copilot · Claude Code · Vercel"),
    ("ფაზები 1–7", "ფაზა-ფაზა გამოყენება", "აღმოჩენა → განსაზღვრა → დიზაინი → მიწოდება → წარმართვა → გაზომვა → გაუქმება"),
    ("სასწავლო შენიშვნა", "Cursor vs. Claude Code", "სწორი ხელსაწყოს არჩევა მშენებლობის მომენტისთვის"),
]
y = Inches(1.95)
for tag, title, sub in agenda:
    add_rect(s, Inches(0.9), y, Inches(2.1), Inches(0.9), CARD_BG)
    add_text(s, Inches(0.95), y, Inches(2.0), Inches(0.9), tag, 12.5, NAVY, bold=True,
              align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.05)
    add_text(s, Inches(3.2), y + Inches(0.02), Inches(9.1), Inches(0.4), title, 18, INK, bold=True)
    add_text(s, Inches(3.2), y + Inches(0.44), Inches(9.1), Inches(0.45), sub, 13, SLATE)
    y += Inches(1.03)
add_page_number(s, next_n(), TOTAL_SLIDES)


# ---------- SECTION DIVIDER ----------
def section_slide(module_tag, title, subtitle):
    s = add_slide()
    fill_bg(s, NAVY)
    add_rect(s, Inches(0.9), Inches(3.0), Inches(0.9), Inches(0.06), ORANGE)
    add_text(s, Inches(0.9), Inches(2.35), Inches(10), Inches(0.5), module_tag, 17, TEAL, bold=True)
    add_text(s, Inches(0.9), Inches(3.15), Inches(11.2), Inches(1.3), title, 36, WHITE, bold=True)
    add_text(s, Inches(0.9), Inches(4.35), Inches(10.9), Inches(0.9), subtitle, 17,
              RGBColor(0xC7, 0xCF, 0xDB), line_spacing=1.2)
    add_page_number(s, next_n(), TOTAL_SLIDES, dark=True)
    return s


# ---------- TOOL SLIDE ----------
def tool_slide(module_tag, name, tagline, description, example):
    s = add_slide()
    fill_bg(s, WHITE)
    add_rect(s, 0, 0, Inches(0.18), SLIDE_H, TEAL)
    add_kicker(s, Inches(0.9), Inches(0.5), module_tag)
    add_text(s, Inches(0.9), Inches(0.85), Inches(11), Inches(0.65), name, 34, INK, bold=True)
    add_text(s, Inches(0.9), Inches(1.55), Inches(11.2), Inches(0.55), tagline, 16.5, TEAL, bold=True, line_spacing=1.15)

    add_rect(s, Inches(0.9), Inches(2.25), Inches(11.55), Inches(2.65), CARD_BG)
    add_text(s, Inches(1.2), Inches(2.5), Inches(11.0), Inches(2.15), description, 15, INK, line_spacing=1.3)

    add_rect(s, Inches(0.9), Inches(5.15), Inches(0.06), Inches(1.5), ORANGE)
    add_text(s, Inches(1.15), Inches(5.15), Inches(2.5), Inches(0.35), "მაგალითი", 12, ORANGE, bold=True)
    add_text(s, Inches(1.15), Inches(5.55), Inches(10.9), Inches(1.3), example, 15, SLATE, italic=True, line_spacing=1.25)

    add_page_number(s, next_n(), TOTAL_SLIDES)
    return s


# ---------- PHASE SLIDE ----------
def phase_slide(phase_no, phase_name, tools, example=None):
    s = add_slide()
    fill_bg(s, WHITE)
    add_rect(s, 0, 0, Inches(0.18), SLIDE_H, ORANGE)
    add_kicker(s, Inches(0.9), Inches(0.5), f"ფაზა {phase_no}", color=ORANGE)
    add_text(s, Inches(0.9), Inches(0.85), Inches(11), Inches(0.75), phase_name, 32, INK, bold=True)

    top_y = Inches(1.75)
    max_bottom = Inches(6.85) - (Inches(1.05) if example else Inches(0))

    two_col = len(tools) > 4
    n_cols = 2 if two_col else 1
    n_rows = (len(tools) + n_cols - 1) // n_cols
    row_h_cap = Inches(1.1) if two_col else Inches(1.35)
    row_h = min(row_h_cap, Emu(int((max_bottom - top_y) / n_rows)))
    card_gap = Inches(0.12)
    col_w = Inches(5.7) if two_col else Inches(10.55)
    name_w = Inches(1.95) if two_col else Inches(2.7)
    desc_w = col_w - name_w - Inches(0.15)
    name_size = 12.5 if two_col else 15
    desc_size = 11.5 if two_col else 13.5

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
                  anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.15)

    if example:
        ey = top_y + n_rows * row_h + Inches(0.25)
        add_rect(s, Inches(0.9), ey, Inches(11.55), Inches(1.0), CARD_BG)
        add_text(s, Inches(1.15), ey + Inches(0.08), Inches(2.0), Inches(0.3), "მაგალითი", 11, ORANGE, bold=True)
        add_text(s, Inches(1.15), ey + Inches(0.38), Inches(11.0), Inches(0.58), example, 12.5, SLATE,
                  italic=True, line_spacing=1.15)

    add_page_number(s, next_n(), TOTAL_SLIDES)
    return s


# ================= MODULE 0 =================
section_slide("მოდული 0", "საფუძვლები",
              "ზოგადი დანიშნულების აზროვნებისა და კვლევის ფენა, საიდანაც ყველა პროდუქტის მენეჯერი იწყებს")

tool_slide(
    "მოდული 0 · საფუძვლები", "Claude",
    "ზოგადი დანიშნულების AI ასისტენტი დრაფტინგისა და მსჯელობისთვის",
    "ზოგადი დანიშნულების AI ასისტენტი, რომელიც საჭიროებისამებრ ადგენს, ალამაზებს და გარდაქმნის ტექსტს, ხოლო "
    "აწონ-დაწონის კომპრომისებს, ვიდრე ზედაპირულ შედეგებს გვთავაზობს. მას შეუძლია შეინარჩუნოს კონტექსტი მთელი "
    "პროექტის განმავლობაში Claude Projects-ის მეშვეობით, ასე რომ არ გიწევთ პროდუქტის ხელახლა ახსნა ყოველ სესიაზე.",
    "„აი, 5 მომხმარებლის საჩივარი — დაჯგუფე ისინი თემების მიხედვით და შემომთავაზე, რომელზე ვიმუშაოთ პირველად.“",
)

tool_slide(
    "მოდული 0 · საფუძვლები", "Perplexity",
    "ციტირებული ვებ-კვლევა, სინთეზირებული წყაროებში",
    "დაათვალიერებს ინტერნეტს და აბრუნებს პასუხებს ციტირებული წყაროებით, აერთიანებს მონაცემებს მრავალი "
    "გვერდიდან ერთი ბმულის ნაცვლად. ის შექმნილია კონკრეტულ, აქტუალურ კითხვებზე სწრაფი პასუხების მისაცემად, "
    "რაც ყველაზე მეტად მნიშვნელოვანია ბაზრის ან კონკურენტული კვლევისთვის, რომელიც სწრაფად იცვლება.",
    "„რას აკეთებენ 3 კონკურენტი AI-ზე დაფუძნებულ ონბორდინგში ამჟამად, წყაროებთან ერთად?“",
)

tool_slide(
    "მოდული 0 · საფუძვლები", "Miro",
    "ვიზუალური თანამშრომლობა, ახლა ჩაშენებული AI-თი",
    "ვიზუალური თანამშრომლობის დაფა ჩაშენებული AI-თი, რომელიც ავტომატურად აჯგუფებს სტიკერებსა და უკუკავშირს "
    "თემების მიხედვით და პირდაპირ დაფის შიგთავსიდან აგენერირებს დიაგრამებს, მოგზაურობის რუქებს ან ბრიფებს. "
    "ის მთელ გუნდს რეალურ დროში ერთ საერთო სივრცეში აერთიანებს, ვიდრე ცალკეული ადამიანის მიერ პრომფთინგს.",
    "ჩასვი 30 სამუშაო შეხვედრის სტიკერი და სთხოვე Miro AI-ს დააჯგუფოს ისინი თემების მიხედვით.",
)

# ================= MODULE 0.5 =================
section_slide("მოდული 0.5", "MCP კონექტორები",
              "AI ასისტენტის პირდაპირ დაკავშირება სისტემებთან, სადაც უკვე ცხოვრობს პროდუქტის მენეჯერის სამუშაო")

tool_slide(
    "მოდული 0.5 · MCP კონექტორები", "Atlassian",
    "პლატფორმა: Jira + Confluence",
    "თავად პლატფორმა — Jira ტიკეტებისა და მიწოდების თვალყურის დევნებისთვის, Confluence დოკუმენტაციისთვის — "
    "რომელიც გაცილებით სასარგებლო ხდება, როცა AI ასისტენტთან არის დაკავშირებული MCP-ის მეშვეობით. დამოუკიდებლად "
    "ეს არის ადგილი, სადაც ცხოვრობს პროდუქტის მენეჯერის სამუშაო; დაკავშირებული — ის ხდება რაღაც, რასაც ასისტენტს "
    "შეუძლია პირდაპირ წაუკითხოს და ჩაწეროს.",
    "Jira-ს გახსნა 15 ტიკეტის სტატუსის შესამოწმებლად სტენდაპის წინ.",
)

tool_slide(
    "მოდული 0.5 · MCP კონექტორები", "Rovo",
    "Atlassian-ის MCP კონექტორი",
    "Claude-ს აძლევს პირდაპირ წვდომას წაკითხვისა და ჩაწერისთვის Jira-სა და Confluence-ში, ასე რომ მას შეუძლია "
    "შექმნას ან განაახლოს ტიკეტები, დაარედაქტიროს გვერდები და მოძებნოს ორივე სისტემაში მარტივი ენით, ტაბებს "
    "შორის ხელით კოპირება-ჩასმის გარეშე. ეს Claude-ს გარდაქმნის რაღაცად, რომელსაც შეუძლია იმოქმედოს შენს "
    "სამუშაოზე, და არა უბრალოდ ისაუბროს მასზე.",
    "„მაჩვენე ყველა კრიტიკული შეცდომა EPMCDMETST-ში და შემაჯამე ისინი.“",
)

tool_slide(
    "მოდული 0.5 · MCP კონექტორები", "Figma",
    "დიზაინის ხელსაწყო AI გენერაციით, დაკავშირებული MCP-ით",
    "დიზაინის ხელსაწყო AI ფუნქციებით, რომელიც სწრაფად აგენერირებს განლაგებისა და კომპონენტების ვარიაციებს, "
    "აჩქარებს პირველადი ვიზუალური დიზაინის შექმნას არსებულ დიზაინის სისტემასთან თანმიმდევრულობის შენარჩუნებით. "
    "MCP-ით დაკავშირებული, მისი ფაილის შიგთავსის პირდაპირ წაკითხვაც შესაძლებელია Claude-ის საუბარში ან "
    "კოდირების სესიაში.",
    "„დამიგენერირე ამ პარამეტრების გვერდის 3 განლაგების ვარიანტი.“",
)

tool_slide(
    "მოდული 0.5 · MCP კონექტორები", "GitHub",
    "ვერსიების კონტროლის სანდო წყარო, დაკავშირებული MCP-ით",
    "ინახავს კოდს სრული ვერსიების ისტორიით, რაც უზრუნველყოფს გასაზიარებელ სანდო წყაროს ნებისმიერი აშენებული "
    "პროდუქტისთვის და ქმნის ბუნებრივ გადაცემის წერტილს, თუ მოგვიანებით საინჟინრო გუნდი აიღებს დადასტურებულ "
    "პროტოტიპს. MCP-ით დაკავშირებული, Claude-ს შეუძლია პირდაპირ წაიკითხოს რეპოზიტორიები და შეამოწმოს pull "
    "request-ის სტატუსი.",
    "„შეამოწმე, არის თუ არა PR #482 შერწყმული და მითხარი რა შეიცვალა.“",
)

# ================= MODULE 0.75 =================
section_slide("მოდული 0.75", "შემქმნელი ფენა",
              "კოდის წაკითხვიდან რეალურ, გასაზიარებელ პროტოტიპამდე")

tool_slide(
    "მოდული 0.75 · შემქმნელი ფენა", "Cursor",
    "AI-ორიენტირებული კოდის რედაქტორი ინტერაქტიული აშენებისთვის",
    "AI-ორიენტირებული კოდის რედაქტორი, რომელიც წერს და არედაქტირებს რეალურ, სამუშაო კოდს ჩვეულებრივი ენით "
    "მოცემული ინსტრუქციებიდან, აცნობიერებს და ცვლის მთელ არსებულ კოდბაზას, ცალკეული ფრაგმენტების ნაცვლად. ის "
    "პროდუქტის მენეჯერს აძლევს საშუალებას, პირდაპირ ააშენოს ან შეცვალოს სამუშაო პროტოტიპი, საინჟინრო რესურსის "
    "გარეშე ადრეული ვალიდაციისთვის.",
    "„დაამატე მუქი რეჟიმის გადამრთველი ამ აპლიკაციას.“",
)

tool_slide(
    "მოდული 0.75 · შემქმნელი ფენა", "VS Code",
    "ცნობილი რედაქტორი, რომელზეც საინჟინრო გუნდები სტანდარტიზდებიან",
    "ფართოდ გამოყენებული, ცნობილი კოდირების გარემო, რომელიც ემსახურება როგორც საბაზისო რედაქტორი, რომელზეც "
    "უკვე სტანდარტიზებულია უმეტესი საინჟინრო გუნდი, რაც მას დაბალბარიერიან შესვლის წერტილად აქცევს პროდუქტის "
    "მენეჯერისთვის, რომელიც კოდის დონეზე მუშაობას ცდილობს. დამოუკიდებლად ის მხოლოდ რედაქტორია — მისი AI "
    "შესაძლებლობა მოდის ისეთი გაფართოებიდან, როგორიცაა Copilot.",
    "რეპოზიტორიის გახსნა VS Code-ში, რომ ნახო ფაილი, რომელზეც ინჟინერმა ტიკეტში მიუთითა.",
)

tool_slide(
    "მოდული 0.75 · შემქმნელი ფენა", "Copilot",
    "ჩაშენებული AI დახმარება, ჩვეულებრივ VS Code-ის შიგნით",
    "AI კოდირების ასისტენტი, ჩვეულებრივ გამოყენებული როგორც VS Code გაფართოება, რომელიც მარტივი ენით ხსნის "
    "უცნობ კოდს და გვთავაზობს ჩაშენებულ რედაქტირებებს რედაქტორის დატოვების გარეშე. ეს არის უფრო მარტივი გზა "
    "პროდუქტის მენეჯერისთვის, რომ კომფორტული გახდეს კოდის კითხვასა და მსუბუქ რედაქტირებაში.",
    "სთხოვე Copilot-ს ახსნას, რას აკეთებს დაბნეული ფუნქცია გუნდის წევრის PR-ის განხილვისას.",
)

tool_slide(
    "მოდული 0.75 · შემქმნელი ფენა", "Claude Code",
    "ავტონომიური, ტერმინალზე დაფუძნებული კოდირების აგენტი",
    "ავტონომიური, ტერმინალზე დაფუძნებული კოდირების აგენტი, რომელსაც შეუძლია დაგეგმოს და ბოლომდე შეასრულოს "
    "მრავალსაფეხურიანი ამოცანები — წაიკითხოს ფაილების მთელი საქაღალდე, დაწეროს კოდი მრავალ ფაილში, გაუშვას "
    "ტესტები და გამოასწოროს საკუთარი შეცდომები ნაბიჯ-ნაბიჯ ხელმძღვანელობის გარეშე. Cursor-ის უფრო ინტერაქტიული "
    "რედაქტირების ციკლისგან განსხვავებით, ის შექმნილია იმისთვის, რომ მისცე მიზანი და დატოვო დამოუკიდებლად "
    "სამუშაოდ, რაც მას შესაფერისს ხდის უფრო დიდი, ავტონომიური აშენებისთვის.",
    "„ააშენე 3-ნაბიჯიანი რეგისტრაციის ნაკადის სამუშაო პროტოტიპი ელფოსტის დადასტურებით და პროექტის სტრუქტურა "
    "ნულიდან მოაწყვე.“",
)

tool_slide(
    "მოდული 0.75 · შემქმნელი ფენა", "Vercel",
    "ავტომატური განთავსება, პირდაპირ GitHub-იდან",
    "ავტომატურად განათავსებს კოდს ყოველ GitHub push-ზე, აწარმოებს ცოცხალ, გასაზიარებელ URL-ს ხელით ჰოსტინგის "
    "ან ინფრასტრუქტურის მოწყობის გარეშე. ეს დასრულებულ პროტოტიპს გარდაქმნის რაღაცად, რისი გახსნაც რეალურ "
    "მომხმარებლებს შეუძლიათ ბრაუზერში, კოდის დაწერიდან რამდენიმე წუთში.",
    "რეპოზიტორია განთავსდება signup-flow-prototype.vercel.app-ზე, მზად ადრეული ტესტ-მომხმარებლებისთვის გასაგზავნად.",
)

# ================= PHASE-BY-PHASE =================
section_slide("ფაზები 1–7", "ფაზა-ფაზა გამოყენება",
              "სრული ხელსაწყოების ნაკრების დაკავშირება პროდუქტის სასიცოცხლო ციკლთან, რომელსაც პროდუქტის მენეჯერი უკვე მართავს")

phase_slide(1, "აღმოჩენა", [
    ("Perplexity", "ციტირებული კონკურენტული და საბაზრო კვლევა"),
    ("Miro", "აღმოჩენის ჩანაწერების დაჯგუფება და ცოცხალი სემინარების ჩატარება"),
    ("Rovo", "არსებული Jira/Confluence კონტექსტის მოზიდვა აღმოჩენის შეჯამებაში"),
])

phase_slide(2, "განსაზღვრა", [
    ("Claude", "PRD-ის დრაფტინგი, ენის დახვეწა"),
    ("Rovo", "Confluence PRD გვერდის პირდაპირ შექმნა, აღმოჩენის კონტექსტის გადატანით"),
], example="„დაწერე PRD CSV ექსპორტისთვის და შემდეგ შექმენი ის Confluence გვერდად Product სივრცეში.“")

phase_slide(3, "დიზაინი", [
    ("Figma", "განლაგებისა და კომპონენტების გენერაცია"),
    ("Miro", "მოგზაურობის რუქები, ესკიზები გადაქცეული პროტოტიპებად"),
    ("Cursor", "სწრაფი, ინტერაქტიული პროტოტიპის აშენება ადამიანთან ერთად ხელმძღვანელობით"),
    ("Claude Code", "უფრო დიდი, ავტონომიური აშენება, დაწყებული პროექტის აღწერიდან"),
    ("Copilot", "მსუბუქი კოდის გაგება/რედაქტირება VS Code-ის შიგნით"),
    ("GitHub", "პროტოტიპის კოდის შენახვა და ვერსირება"),
    ("Vercel", "ცოცხალ, გასაზიარებელ ბმულზე განთავსება ადრეული მომხმარებლის ტესტირებისთვის"),
], example="Claude Code აშენებს რეგისტრაციის სრულ ნაკადს აღწერიდან → იტვირთება GitHub-ზე → ავტომატურად "
           "ინთავსება Vercel-ზე → ბმული ეგზავნება 5 ტესტ-მომხმარებელს იმავე დღეს.")

phase_slide(4, "მიწოდება", [
    ("Rovo", "ტიკეტების მასობრივი განახლება, სტატუსის შემოწმება მარტივი ენით"),
    ("GitHub", "PR სტატუსის შემოწმება, კომიტების დაკავშირება ტიკეტებთან"),
    ("Cursor / VS Code / Copilot", "პროდუქტის მენეჯერის მიერ მცირე კონფიგურაციის ცვლილებების პირდაპირ შეტანა"),
], example="„გადაიტანე ყველა ტიკეტი, რომელიც მონიშნულია 'ready for QA'-ით, სვეტში 'In Testing'.“")

phase_slide(5, "წარმართვა", [
    ("Claude", "გამოშვების შენიშვნებისა და გაშვების კომუნიკაციების წერა"),
    ("Miro", "რეტროსპექტივის სტიკერების კატეგორიზებულ შეჯამებად გადაქცევა"),
    ("Rovo", "გამოშვებასთან დაკავშირებული ტიკეტების სტატუსის შეჯამება"),
], example="„შემაჯამე v2.3 გამოშვებასთან დაკავშირებული ყველა ტიკეტის სტატუსი.“")

phase_slide(6, "გაზომვა", [
    ("Claude", "ექსპორტირებული ანალიტიკის/დაშბორდის მონაცემების ინტერპრეტაცია და შეჯამება — როგორ მიმდინარეობს გაშვება"),
    ("Perplexity", "გაშვების მეტრიკების შედარება საჯაროდ გამოქვეყნებულ ინდუსტრიის ან კონკურენტების მაჩვენებლებთან"),
    ("Rovo", "მონიტორინგის მიგნებების ტიკეტებად გადაქცევა Jira-ში; გამოშვებასთან დაკავშირებული ტიკეტების "
             "რაოდენობა როგორც სტაბილურობის მაჩვენებელი"),
], example="„აი, პირველი კვირის რეგისტრაციისა და აქტივაციის მონაცემები CSV ფაილში — მითხარი, რა მიდის კარგად "
           "და რას სჭირდება ყურადღება.“")

phase_slide(7, "გაუქმება", [
    ("Claude", "გაუქმების/მიგრაციის კომუნიკაციების წერა"),
    ("Rovo", "დაკავშირებული ტიკეტების დახურვა და დოკუმენტაციის მიბმა"),
], example="„დახურე ყველა ტიკეტი, რომელიც დაკავშირებულია მოძველებულ საანგარიშო ხელსაწყოსთან და დაურთე "
           "გაუქმების შეტყობინება.“")

# ================= TEACHING NOTE =================
s = add_slide()
fill_bg(s, WHITE)
add_rect(s, 0, 0, Inches(0.18), SLIDE_H, TEAL)
add_kicker(s, Inches(0.9), Inches(0.55), "სასწავლო შენიშვნა")
add_text(s, Inches(0.9), Inches(0.9), Inches(11.3), Inches(0.7),
          "Cursor vs. Claude Code", 30, INK, bold=True)
add_text(s, Inches(0.9), Inches(1.6), Inches(11.3), Inches(0.65),
          "ღირს ცალკე აღინიშნოს — ორივე ერთნაირად გამოიყურება არატექნიკური აუდიტორიისთვის.",
          14.5, SLATE, italic=True, line_spacing=1.2)

col_w = Inches(5.6)
col_h = Inches(4.0)
y0 = Inches(2.4)
add_rect(s, Inches(0.9), y0, col_w, col_h, CARD_BG)
add_rect(s, Inches(0.9), y0, col_w, Inches(0.08), TEAL)
add_text(s, Inches(1.2), y0 + Inches(0.3), col_w - Inches(0.6), Inches(0.5), "Cursor", 20, NAVY, bold=True)
add_text(s, Inches(1.2), y0 + Inches(0.95), col_w - Inches(0.6), Inches(2.9),
          "მარყუჟში დარჩენისთვის — კოდის ცვლილებების ყურება და მართვა რედაქტორის შიგნით, როცა ისინი ხდება.\n\n"
          "უკეთესია: სწრაფი შესწორებებისთვის, ინტერაქტიული იტერაციისთვის ადამიანის მართვით.",
          14.5, INK, line_spacing=1.3)

x1 = Inches(6.85)
add_rect(s, x1, y0, col_w, col_h, CARD_BG)
add_rect(s, x1, y0, col_w, Inches(0.08), ORANGE)
add_text(s, x1 + Inches(0.3), y0 + Inches(0.3), col_w - Inches(0.6), Inches(0.5), "Claude Code", 20, NAVY, bold=True)
add_text(s, x1 + Inches(0.3), y0 + Inches(0.95), col_w - Inches(0.6), Inches(2.9),
          "უფრო დიდი ამოცანის გადაცემისთვის და დამოუკიდებლად მუშაობის საშუალების მისაცემად, ყოველი ნაბიჯის "
          "ნაცვლად ბოლოს შემოწმებით.\n\nუკეთესია: უფრო დიდი მშენებლობის სამუშაოსთვის, ბოლომდე ავტონომიური "
          "აშენებისთვის.",
          14.5, INK, line_spacing=1.3)

add_text(s, Inches(0.9), Inches(6.65), Inches(11.3), Inches(0.4),
          "ორივე მნიშვნელოვანია — სხვადასხვა სიტუაციისთვის.", 15, SLATE, italic=True, align=PP_ALIGN.CENTER)
add_page_number(s, next_n(), TOTAL_SLIDES)

# ================= CLOSING =================
s = add_slide()
fill_bg(s, NAVY)
add_rect(s, Inches(0.9), Inches(2.55), Inches(0.9), Inches(0.06), TEAL)
add_text(s, Inches(0.9), Inches(2.8), Inches(11.2), Inches(0.9), "ერთი ხელსაწყოების ნაკრები, ყველა ფაზისთვის",
          30, WHITE, bold=True, line_spacing=1.15)
add_text(s, Inches(0.9), Inches(3.85), Inches(11.0), Inches(1.6),
          "საფუძვლები აზროვნებისთვის, კონექტორები რეალურ სისტემებზე ზემოქმედებისთვის და შემქმნელი ფენა იდეების "
          "გასაზიარებელ პროტოტიპებად გადასაქცევად — გადანაწილებული აღმოჩენის, განსაზღვრის, დიზაინის, მიწოდების, "
          "წარმართვისა და გაუქმების ფაზებზე.",
          16, RGBColor(0xC7, 0xCF, 0xDB), line_spacing=1.35)
add_page_number(s, next_n(), TOTAL_SLIDES, dark=True)

out_path = "decks/AI_Tools_PM_Lifecycle_KA.pptx"
prs.save(out_path)
print(f"Saved {out_path} with {len(prs.slides._sldIdLst)} slides")
