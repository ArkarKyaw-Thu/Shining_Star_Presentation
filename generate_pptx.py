import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.xmlchemy import OxmlElement

# MSSD / Shining Star Brand Colors
GREEN = RGBColor(0x00, 0xB1, 0x4F)
GREEN_DARK = RGBColor(0x17, 0x66, 0x3B)
GREEN_SOFT = RGBColor(0xDA, 0xF8, 0xDE)
GREEN_PALE = RGBColor(0xF0, 0xFA, 0xF4)
GOLD = RGBColor(0xDE, 0xAD, 0x3D)
RED = RGBColor(0xC7, 0x31, 0x37)
INK = RGBColor(0x17, 0x21, 0x1F)
MUTED = RGBColor(0x5F, 0x6D, 0x68)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
BG_GREY = RGBColor(0xF0, 0xF2, 0xF1)
BORDER = RGBColor(0xDC, 0xE6, 0xE1)

BG_SUNRISE = RGBColor(0xD3, 0xE3, 0xDA)
BG_DAY = RGBColor(0xBF, 0xDD, 0xEE)
BG_AFTERNOON = RGBColor(0xDA, 0xE2, 0xD3)
BG_SUNSET = RGBColor(0xDF, 0xD4, 0xC6)
BG_EVENING = RGBColor(0x13, 0x33, 0x28)

FONT_EN = "Segoe UI"
FONT_MM = "Pyidaungsu"


def add_fade_transition(slide):
    transition = OxmlElement("p:transition")
    transition.set("spd", "med")
    fade = OxmlElement("p:fade")
    transition.append(fade)
    slide._element.append(transition)


def set_bg(slide, color):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_rect(slide, x, y, w, h, fill_color, border_color=None, border_pt=1.0, rounded=True):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shp = slide.shapes.add_shape(shape_type, Inches(x), Inches(y), Inches(w), Inches(h))
    shp.fill.solid()
    shp.fill.fore_color.rgb = fill_color
    if border_color:
        shp.line.color.rgb = border_color
        shp.line.width = Pt(border_pt)
    else:
        shp.line.fill.background()
    if rounded:
        try:
            shp.adjustments[0] = 0.12
        except Exception:
            pass
    return shp


def add_text(slide, x, y, w, h, text, size=14, bold=False, color=INK, align=PP_ALIGN.LEFT, font=FONT_EN):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Pt(2)
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.name = font
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    return tb


def add_header(slide, active_idx, time_badge, title, subtitle, dark=False):
    # Top timeline bar
    bar_bg = RGBColor(0x1B, 0x45, 0x36) if dark else RGBColor(0xD6, 0xE3, 0xDC)
    add_rect(slide, 0, 0, 13.333, 0.58, bar_bg, border_color=None, rounded=False)
    logo_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets", "mssd_logo_header.png")
    if os.path.exists(logo_path):
        slide.shapes.add_picture(logo_path, Inches(0.32), Inches(0.11), height=Inches(0.36))
    else:
        add_rect(slide, 0.35, 0.12, 0.34, 0.34, GREEN, rounded=True)
        add_text(slide, 0.35, 0.14, 0.34, 0.3, "SS", size=11, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
        add_text(slide, 0.78, 0.15, 2.0, 0.3, "MSSD Mobile SR", size=12, bold=True, color=WHITE if dark else GREEN_DARK)

    labels = ["Intro", "Login", "Route", "Pre-Call", "Call/Cart", "Post-Call", "Phone Sale", "Sync", "Logout"]
    start_x = 3.2
    for i, lbl in enumerate(labels):
        is_act = (i == active_idx)
        pill_c = GREEN if is_act else (RGBColor(0x25, 0x57, 0x45) if dark else BG_GREY)
        txt_c = WHITE if is_act else (RGBColor(0xB8, 0xD8, 0xC9) if dark else MUTED)
        add_rect(slide, start_x + i * 1.08, 0.13, 1.0, 0.32, pill_c, rounded=True)
        add_text(slide, start_x + i * 1.08, 0.15, 1.0, 0.28, lbl, size=9, bold=is_act, color=txt_c, align=PP_ALIGN.CENTER)

    # Time badge
    badge_bg = RGBColor(0x2A, 0x5A, 0x47) if dark else GREEN_SOFT
    badge_tc = GOLD if dark else GREEN_DARK
    add_rect(slide, 0.55, 0.80, 3.6, 0.32, badge_bg, rounded=True)
    add_text(slide, 0.65, 0.83, 3.4, 0.26, time_badge, size=10.5, bold=True, color=badge_tc)

    # Title & Myanmar Subtitle
    add_text(slide, 0.55, 1.18, 12.2, 0.52, title, size=27, bold=True, color=WHITE if dark else INK)
    add_text(slide, 0.55, 1.72, 12.2, 0.42, subtitle, size=13.5, bold=False, color=RGBColor(0xC8, 0xE2, 0xD6) if dark else MUTED, font=FONT_MM)


def add_step_cards(slide, steps, dark=False, start_y=2.35, card_h=1.28, gap=1.48):
    for i, (en_t, mm_d) in enumerate(steps):
        y = start_y + i * gap
        card_bg = RGBColor(0x1E, 0x4B, 0x3B) if dark else WHITE
        card_bd = GOLD if (dark and i == 0) else (GREEN if i == 0 else BORDER)
        add_rect(slide, 0.55, y, 6.7, card_h, card_bg, border_color=card_bd, border_pt=1.5 if i == 0 else 1.0)
        # Step circle
        circ = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.75), Inches(y + (card_h - 0.44) / 2), Inches(0.44), Inches(0.44))
        circ.fill.solid()
        circ.fill.fore_color.rgb = GREEN if i == 0 else GREEN_SOFT
        circ.line.fill.background()
        add_text(slide, 0.75, y + (card_h - 0.30) / 2, 0.44, 0.30, str(i + 1), size=12.5, bold=True, color=WHITE if i == 0 else GREEN_DARK, align=PP_ALIGN.CENTER)

        add_text(slide, 1.36, y + 0.12, 5.65, 0.32, en_t, size=13.5, bold=True, color=WHITE if dark else INK)
        add_text(slide, 1.36, y + 0.45, 5.65, card_h - 0.50, mm_d, size=10.8, bold=False, color=RGBColor(0xD2, 0xE8, 0xDD) if dark else MUTED, font=FONT_MM)


def add_phone_frame(slide, app_title, active_bottom_tab=0, show_plan_tabs=None, sync_badge=None):
    px, py, pw, ph = 8.45, 2.08, 3.65, 5.05
    # Outer bezel
    add_rect(slide, px, py, pw, ph, RGBColor(0x18, 0x22, 0x1E), border_color=RGBColor(0x3A, 0x4D, 0x45), border_pt=2.0)
    # Inner screen
    sx, sy, sw, sh = px + 0.13, py + 0.13, pw - 0.26, ph - 0.26
    add_rect(slide, sx, sy, sw, sh, BG_GREY, rounded=True)
    # AppBar
    add_rect(slide, sx, sy, sw, 0.56, GREEN, rounded=False)
    add_text(slide, sx + 0.14, sy + 0.16, sw - 0.3, 0.3, app_title, size=12, bold=True, color=WHITE)

    content_top = sy + 0.62
    if show_plan_tabs is not None:
        add_rect(slide, sx, sy + 0.56, sw, 0.34, WHITE, border_color=BORDER, border_pt=0.75, rounded=False)
        tab_names = ["PRE-CALL", "CALL", "POST-CALL"]
        tw = sw / 3.0
        for idx, tn in enumerate(tab_names):
            is_a = (idx == show_plan_tabs)
            is_locked = (idx > show_plan_tabs)
            label = f"🔒 {tn}" if is_locked else tn
            clr = GREEN if is_a else (RGBColor(0xBD, 0xBD, 0xBD) if is_locked else INK)
            add_text(slide, sx + idx * tw, sy + 0.61, tw, 0.24, label, size=7.8, bold=is_a, color=clr, align=PP_ALIGN.CENTER)
            if is_a:
                add_rect(slide, sx + idx * tw + 0.08, sy + 0.87, tw - 0.16, 0.04, RGBColor(0x06, 0xD6, 0xA0), rounded=False)
        content_top = sy + 0.98

    # Bottom Navigation
    if active_bottom_tab is not None:
        nav_y = sy + sh - 0.48
        add_rect(slide, sx, nav_y, sw, 0.48, GREEN, rounded=False)
        navs = ["Plan Sale", "Phone Sale", f"Sync ({sync_badge})" if sync_badge else "Sync", "General"]
        nw = sw / 4.0
        for idx, nm in enumerate(navs):
            is_a = (idx == active_bottom_tab)
            add_text(slide, sx + idx * nw, nav_y + 0.13, nw, 0.25, nm, size=7.8, bold=is_a, color=WHITE if is_a else RGBColor(0x9C, 0xDF, 0xB8), align=PP_ALIGN.CENTER)

    return sx, content_top, sw


def add_hand_badge(slide, x, y, label="Tap Here"):
    # Ripple circle
    c = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x - 0.12), Inches(y - 0.12), Inches(0.36), Inches(0.36))
    c.fill.solid()
    c.fill.fore_color.rgb = GOLD
    c.line.color.rgb = WHITE
    c.line.width = Pt(2)
    # Callout tag
    add_rect(slide, x + 0.30, y - 0.12, 1.45, 0.34, GOLD, border_color=WHITE, border_pt=1.2)
    add_text(slide, x + 0.34, y - 0.08, 1.38, 0.26, f"👆 {label}", size=9.5, bold=True, color=INK, align=PP_ALIGN.CENTER)


def add_notes(slide, text):
    slide.notes_slide.notes_text_frame.text = text


def build_presentation(output_path):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # ---------------- SLIDE 1: INTRO ----------------
    s1 = prs.slides.add_slide(blank)
    set_bg(s1, BG_SUNRISE)
    add_fade_transition(s1)
    # Sun accent
    sun = s1.shapes.add_shape(MSO_SHAPE.OVAL, Inches(11.1), Inches(0.85), Inches(1.4), Inches(1.4))
    sun.fill.solid()
    sun.fill.fore_color.rgb = RGBColor(0xFF, 0xD9, 0x7D)
    sun.line.fill.background()

    add_rect(s1, 0.55, 0.65, 3.5, 0.38, GREEN_SOFT, rounded=True)
    add_text(s1, 0.65, 0.70, 3.3, 0.28, "🌅 DAILY SALES WORKFLOW", size=11, bold=True, color=GREEN_DARK)
    add_text(s1, 0.55, 1.35, 10.5, 0.9, "Mobile SR: A Day in the Life", size=44, bold=True, color=GREEN_DARK)
    add_text(s1, 0.55, 2.25, 11.2, 0.6, "Shining Star (MSSD) အရောင်းဝန်ထမ်း တစ်နေ့တာ လုပ်ငန်းစဉ်", size=22, bold=True, color=INK, font=FONT_MM)
    add_text(
        s1, 0.55, 2.95, 11.2, 0.7,
        "မနက်ပိုင်း Login ဝင်ချိန်မှစ၍ ဆိုင်အရောက် Plan Sale (Pre-Call / Call / Post-Call)၊ နေ့လယ်ပိုင်း Phone Sale နှင့် ညနေပိုင်း Data Sync / Logout အထိ",
        size=14, color=MUTED, font=FONT_MM
    )

    # Journey Flow Strip
    journey = [
        ("STEP 1", "Login & Sync", "မနက်ပိုင်း စတင်ခြင်း"),
        ("STEP 2", "Shop Route", "ဆိုင်သို့ ထွက်ခွာခြင်း"),
        ("STEP 3", "Plan & Post-Call", "ဆိုင်အရောက် Order"),
        ("STEP 4", "Phone Sale", "ဖုန်းဆက် မှာယူမှု"),
        ("STEP 5", "Sync & Logout", "ညနေပိုင်း ပိတ်သိမ်းခြင်း"),
    ]
    for idx, (tm, en, mm) in enumerate(journey):
        cx = 0.55 + idx * 2.50
        add_rect(s1, cx, 4.25, 2.22, 2.05, WHITE, border_color=GREEN if idx == 0 else BORDER, border_pt=1.5)
        add_rect(s1, cx + 0.16, 4.42, 1.15, 0.28, GREEN_SOFT, rounded=True)
        add_text(s1, cx + 0.16, 4.45, 1.15, 0.24, tm, size=9.5, bold=True, color=GREEN_DARK, align=PP_ALIGN.CENTER)
        add_text(s1, cx + 0.16, 4.90, 1.9, 0.4, en, size=14, bold=True, color=INK)
        add_text(s1, cx + 0.16, 5.38, 1.9, 0.6, mm, size=11, color=MUTED, font=FONT_MM)
        if idx < 4:
            add_text(s1, cx + 2.23, 5.05, 0.28, 0.4, "→", size=18, bold=True, color=GREEN, align=PP_ALIGN.CENTER)

    add_notes(s1, "Welcome everyone! Today we walk through a full 'Day in the Life' of a Shining Star (MSSD) Mobile Sales Representative from morning Login to evening Logout.")

    # ---------------- SLIDE 2: MORNING LOGIN (EXACT Flutter LoginScreen) ----------------
    s2 = prs.slides.add_slide(blank)
    set_bg(s2, BG_SUNRISE)
    add_fade_transition(s2)
    add_header(s2, 1, "🌤️ MORNING START", "Morning Login & Data Download", "မနက်ပိုင်း အလုပ်စတင်ခြင်း — App ထဲက screen မှာပြထားသည့်အတိုင်း Login ဝင်ပြီး Master Data Download ဆွဲခြင်း")
    add_step_cards(s2, [
        ("Enter Credentials & Remember me", "Username / Password ရိုက်ထည့်ပြီး Remember me အမှန်ခြစ်ထားပါ။ (မျက်လုံး icon ဖြင့် ကြည့်နိုင်သည်)"),
        ("Tap Gold \"SIGN IN\" Button", "Internet စစ်ဆေးပြီး Login ဝင်ရောက်ပါမည်။ (sales_rep Role ဖြစ်ပါက Data Download သို့ ဆက်သွားသည်)"),
        ("Data Download (0% → 100%)", "Suppliers, Products, Promotions, Customers, Zone Price, Sale Report, Volume Discount များ အလိုအလျောက် Download ဆွဲပါမည်။"),
    ])

    # Exact LoginScreen phone mockup (no AppBar: green top hero + white rounded sheet)
    BRAND_GREEN = RGBColor(0x2B, 0x9A, 0x58)
    GOLD_TEXT = RGBColor(0x16, 0x10, 0x04)
    INPUT_BG = RGBColor(0xF0, 0xF2, 0xF1)
    INPUT_BD = RGBColor(0xE4, 0xE8, 0xE6)
    HINT_CLR = RGBColor(0x9A, 0xA2, 0x9F)
    VER_CLR = RGBColor(0x9B, 0xA3, 0xA0)

    px, py, pw, ph = 8.45, 2.08, 3.65, 5.05
    add_rect(s2, px, py, pw, ph, RGBColor(0x18, 0x22, 0x1E), border_color=RGBColor(0x3A, 0x4D, 0x45), border_pt=2.0)
    sx, sy, sw, sh = px + 0.13, py + 0.13, pw - 0.26, ph - 0.26
    # Outer screen green hero
    add_rect(s2, sx, sy, sw, sh, BRAND_GREEN, rounded=True)
    # Status bar
    add_text(s2, sx + 0.18, sy + 0.06, 1.0, 0.22, "", size=8, bold=True, color=WHITE)
    add_text(s2, sx + sw - 1.1, sy + 0.06, 0.92, 0.22, "▲ 5G ▮", size=8, bold=True, color=WHITE, align=PP_ALIGN.RIGHT)
    # White sheet overlapping bottom of hero
    sheet_y = sy + 0.88
    sheet_h = sh - 0.88
    add_rect(s2, sx, sheet_y, sw, sheet_h, WHITE, rounded=True)
    # Square bottom corners overlay for clean flat bottom
    add_rect(s2, sx, sheet_y + sheet_h - 0.35, sw, 0.35, WHITE, rounded=False)

    # Real MSSD logo image
    logo_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets", "mssd1.png")
    if os.path.exists(logo_path):
        s2.shapes.add_picture(logo_path, Inches(sx + 0.18), Inches(sheet_y + 0.14), width=Inches(1.55))

    # Welcome back
    add_text(s2, sx + 0.20, sheet_y + 0.72, sw - 0.40, 0.36, "Welcome back", size=15.5, bold=True, color=INK)

    # Username field
    add_text(s2, sx + 0.20, sheet_y + 1.16, sw - 0.40, 0.24, "Username", size=9.5, bold=False, color=INK)
    add_rect(s2, sx + 0.20, sheet_y + 1.42, sw - 0.40, 0.42, INPUT_BG, border_color=INPUT_BD, border_pt=1.0)
    add_text(s2, sx + 0.30, sheet_y + 1.50, sw - 0.60, 0.26, "👤  Enter your username", size=9.2, color=HINT_CLR)

    # Password field
    add_text(s2, sx + 0.20, sheet_y + 1.94, sw - 0.40, 0.24, "Password", size=9.5, bold=False, color=INK)
    add_rect(s2, sx + 0.20, sheet_y + 2.20, sw - 0.40, 0.42, INPUT_BG, border_color=INPUT_BD, border_pt=1.0)
    add_text(s2, sx + 0.30, sheet_y + 2.28, sw - 0.90, 0.26, "🔒  Enter your password", size=9.2, color=HINT_CLR)
    add_text(s2, sx + sw - 0.56, sheet_y + 2.28, 0.32, 0.26, "👁", size=9.5, color=MUTED, align=PP_ALIGN.RIGHT)

    # Remember me checkbox
    add_rect(s2, sx + 0.22, sheet_y + 2.76, 0.17, 0.17, WHITE, border_color=MUTED, border_pt=1.2, rounded=False)
    add_text(s2, sx + 0.46, sheet_y + 2.72, 2.0, 0.24, "Remember me", size=9.5, color=INK)

    # Gold SIGN IN button (RoundedButton)
    add_rect(s2, sx + 0.20, sheet_y + 3.08, sw - 0.40, 0.46, GOLD, border_color=RGBColor(0xC6, 0x8A, 0x1D), border_pt=1.0)
    add_text(s2, sx + 0.20, sheet_y + 3.17, sw - 0.40, 0.28, "SIGN IN", size=10.5, bold=True, color=GOLD_TEXT, align=PP_ALIGN.CENTER)

    # Footer Version
    add_text(s2, sx + 0.20, sheet_y + sheet_h - 0.28, sw - 0.40, 0.22, "Version 1.0.0 (8)", size=7.8, color=VER_CLR, align=PP_ALIGN.CENTER)

    add_hand_badge(s2, 11.45, 6.26, "Tap SIGN IN")
    add_notes(s2, "Exact replica of lib/src/screen/auth/login/index.dart: Brand green hero gradient, white rounded sheet, MSSD logo (mssd1.png), Welcome back heading, Username & Password fields, Remember me checkbox, gold SIGN IN RoundedButton, and Version 1.0.0 (8) footer. Next screen: Data Download (download.dart).")

    # ---------------- SLIDE 3: BUS ROUTE TO SHOP ----------------
    s3 = prs.slides.add_slide(blank)
    set_bg(s3, BG_DAY)
    add_fade_transition(s3)
    add_header(s3, 2, "☀️ ON THE ROAD (PLAN ROUTE)", "Heading to Customer Shop (Route Visit)", "လမ်းကြောင်းအတိုင်း ဆိုင်သို့ ထွက်ခွာခြင်း — ကားဖြင့် Customer ဆိုင်သို့ သွားရောက်တွေ့ဆုံခြင်း")

    # Grass & Road
    add_rect(s3, 0, 5.15, 13.333, 0.55, RGBColor(0x6D, 0xBC, 0x71), rounded=False)
    add_rect(s3, 0, 5.65, 13.333, 1.85, RGBColor(0x37, 0x3F, 0x42), rounded=False)
    for d in range(12):
        add_rect(s3, 0.35 + d * 1.1, 6.50, 0.6, 0.10, RGBColor(0xFF, 0xD5, 0x4F), rounded=False)

    # Info Banner
    add_rect(s3, 0.55, 2.38, 5.2, 1.25, WHITE, border_color=GREEN, border_pt=2.0)
    add_text(s3, 0.75, 2.50, 4.8, 0.3, "ROUTE PLAN #01 — YANGON NORTH", size=10.5, bold=True, color=GREEN)
    add_text(s3, 0.75, 2.82, 4.8, 0.36, "Target Shop: Shwe Pyi Tan Minimart", size=15, bold=True, color=INK)
    add_text(s3, 0.75, 3.20, 4.8, 0.32, "ဆိုင်သို့ ရောက်ရှိပါက App ဖွင့်၍ Pre-Call မှ စတင်မည်", size=11, color=MUTED, font=FONT_MM)

    # Editable SR Bus Illustration (parked directly in front of the shop)
    bx, by = 9.20, 4.92
    # Subtle motion trail / arrow leading from left to the parked bus
    arr = s3.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(5.85), Inches(5.68), Inches(2.95), Inches(0.36))
    arr.fill.solid()
    arr.fill.fore_color.rgb = GOLD
    arr.line.fill.background()

    # Shop Building (drawn behind the bus so the bus parks in front of it)
    shx, shy = 9.1, 3.15
    add_rect(s3, shx, shy + 0.55, 3.3, 1.95, WHITE, border_color=BORDER, border_pt=2.0, rounded=False)
    add_rect(s3, shx + 0.2, shy, 2.9, 0.52, GREEN_DARK, rounded=True)
    add_text(s3, shx + 0.2, shy + 0.12, 2.9, 0.32, "SHWE PYI TAN MART", size=12.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_rect(s3, shx - 0.1, shy + 0.55, 3.5, 0.35, GREEN, rounded=False)
    add_rect(s3, shx + 0.35, shy + 1.15, 0.85, 1.35, GREEN_SOFT, border_color=GREEN_DARK, border_pt=1.5, rounded=False)
    add_rect(s3, shx + 1.45, shy + 1.15, 1.50, 0.95, RGBColor(0xE3, 0xF7, 0xFF), border_color=GREEN_DARK, border_pt=1.5, rounded=False)
    # GPS Pin above Shop
    add_rect(s3, shx + 1.0, shy - 0.55, 1.3, 0.38, RED, rounded=True)
    add_text(s3, shx + 1.0, shy - 0.50, 1.3, 0.3, "📍 ARRIVED", size=10, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

    # SR Bus drawn in front of the shop
    add_rect(s3, bx, by, 3.1, 1.25, GREEN, border_color=GREEN_DARK, border_pt=2.0)
    add_rect(s3, bx + 0.05, by + 0.68, 3.0, 0.22, WHITE, rounded=False)
    add_rect(s3, bx + 0.05, by + 0.88, 3.0, 0.08, GOLD, rounded=False)
    add_rect(s3, bx + 2.25, by + 0.16, 0.68, 0.45, RGBColor(0xD8, 0xF3, 0xFF), border_color=GREEN_DARK)
    add_rect(s3, bx + 1.35, by + 0.16, 0.78, 0.42, RGBColor(0xD8, 0xF3, 0xFF), border_color=GREEN_DARK)
    add_text(s3, bx + 0.18, by + 0.22, 1.1, 0.38, "MSSD SR", size=13, bold=True, color=WHITE)
    for wx in (bx + 0.55, bx + 2.25):
        w = s3.shapes.add_shape(MSO_SHAPE.OVAL, Inches(wx), Inches(by + 1.00), Inches(0.48), Inches(0.48))
        w.fill.solid()
        w.fill.fore_color.rgb = RGBColor(0x22, 0x2B, 0x28)
        w.line.color.rgb = WHITE
        w.line.width = Pt(2)

    add_notes(s3, "Tip for PowerPoint Animation: Group the Bus shapes and apply Animations -> Motion Paths -> Lines (Right) so the bus smoothly drives to the shop during your live talk!")

    # ---------------- SLIDE 4: PRE-CALL (EXACT Flutter PreCallScreen + DisplayScreen) ----------------
    s4 = prs.slides.add_slide(blank)
    set_bg(s4, BG_SUNRISE)
    add_fade_transition(s4)
    add_header(s4, 3, "📍 AT THE SHOP (STEP 1)", "Pre-Call: Customer, GPS & Display Photo", "ဆိုင်ရောက်ရှိပြီး Customer ရွေးချယ်ခြင်း၊ Location မှတ်တမ်းတင်ခြင်းနှင့် Display ပုံရိုက်သိမ်းခြင်း")
    add_step_cards(s4, [
        ("Select Customer Shop", "Customer field နှိပ် → Plan Customers screen မှ Shwe Pyi Tan Mart ရွေးချယ် → “ဆိုင်ရှင်ကို နှုတ်ဆက်ပါ” Done နှိပ်ပါ။"),
        ("Tap GPS Pin to Record Location", "App Bar ညာဘက်ထောင့်ရှိ Location Pin icon ကိုနှိပ်၍ လက်ရှိ GPS တည်နေရာကို Snackbar ဖြင့် မှတ်တမ်းတင်ပါ။"),
        ("Capture Display Photo (ပုံရိုက်သိမ်းခြင်း)", "Photo icon နှိပ်ပြီး Display screen မှ Camera ဖြင့် ပုံရိုက်ကာ Gold Save ခလုတ်နှိပ်၍ သိမ်းဆည်းပါ။"),
        ("Tap Gold \"Next\" Button", "Customer, Location နှင့် Display Photo ပြီးစီးပါက Next နှိပ်၍ CALL tab သို့ ဆက်လက်ဝင်ရောက်ပါ။"),
    ], start_y=2.28, card_h=1.06, gap=1.20)
    sx, sy, sw = add_phone_frame(s4, "Sale Management          📷  📍", active_bottom_tab=0, show_plan_tabs=0)
    # Exact CustomerSelectionField
    add_rect(s4, sx + 0.14, sy + 0.10, sw - 0.28, 0.68, WHITE, border_color=RGBColor(0xE4, 0xE8, 0xE6), border_pt=1.2)
    add_rect(s4, sx + 0.26, sy + 0.23, 0.42, 0.42, GREEN_SOFT, rounded=True)
    add_text(s4, sx + 0.26, sy + 0.30, 0.42, 0.28, "👤", size=11, color=RGBColor(0x2B, 0x9A, 0x58), align=PP_ALIGN.CENTER)
    add_text(s4, sx + 0.78, sy + 0.18, sw - 1.25, 0.22, "Customer", size=8.5, bold=True, color=MUTED)
    add_text(s4, sx + 0.78, sy + 0.40, sw - 1.25, 0.28, "Shwe Pyi Tan Mart", size=10.5, bold=True, color=INK)
    add_text(s4, sx + sw - 0.48, sy + 0.31, 0.26, 0.26, "⌄", size=12, bold=True, color=RGBColor(0x2B, 0x9A, 0x58), align=PP_ALIGN.CENTER)

    # Exact Gold RoundedButton ("Next")
    add_rect(s4, sx + 0.14, sy + 0.90, sw - 0.28, 0.46, GOLD, border_color=RGBColor(0xC6, 0x8A, 0x1D), border_pt=1.0)
    add_text(s4, sx + 0.14, sy + 0.99, sw - 0.28, 0.28, "Next", size=10.5, bold=True, color=RGBColor(0x16, 0x10, 0x04), align=PP_ALIGN.CENTER)

    # PlatformSnackbar.success
    add_rect(s4, sx + 0.12, sy + 2.86, sw - 0.24, 0.36, RGBColor(0x2B, 0x9A, 0x3A), rounded=True)
    add_text(s4, sx + 0.20, sy + 2.93, sw - 0.40, 0.24, "Location: 16.8409, 96.1735", size=8.2, bold=True, color=WHITE)

    add_hand_badge(s4, 11.45, 2.38, "Tap 📷 Photo")
    add_notes(s4, "Exact replica of PreCallScreen (pre_call.dart) + CustomerScreen (customer/index.dart: Plan Customers list & 'ဆိုင်ရှင်ကို နှုတ်ဆက်ပါ' greeting dialog) + DisplayScreen (display/index.dart: Camera -> Photo * preview -> Gold Save), then Next to enter CALL tab.")

    # ---------------- SLIDE 5: CALL & CART (EXACT Flutter CallScreen + SaleCartScreen) ----------------
    s5 = prs.slides.add_slide(blank)
    set_bg(s5, BG_SUNRISE)
    add_fade_transition(s5)
    add_header(s5, 4, "🛒 AT THE SHOP (STEP 2)", "Call: Products, Price/Qty Edit & Cart", "CALL tab တွင် ကုန်ပစ္စည်းရွေးထည့်ပြီး Cart ထဲတွင် ဈေးနှုန်း/အရေအတွက် ပြင်ဆင်ကာ Order သိမ်းဆည်းခြင်း")
    add_step_cards(s5, [
        ("CALL Tab — Tap \"+\" to Add Quantity", "Tax, Qty (FOC), Line (5%), Volume (2%) promo tags များပါသော Product card တွင် (+) ကိုနှိပ်၍ Qty တိုးထည့်နိုင်သည်။"),
        ("Long-Press Qty to Type & Open Cart", "Qty ကို ဖိထား (Long-press) ၍ Enter quantity dialog ထဲတွင် တိုက်ရိုက်ရိုက်ထည့်ပြီး OK → Cart icon ကိုနှိပ်ပါ။"),
        ("Tap Cart Item to Edit Price / Qty", "Cart ထဲတွင် [FOC] (Qty), Disc 5.0% (Line), Tax 5% Excl. ပါဝင်ပြီး Item တစ်ချက်နှိပ်၍ Price / Qty ပြင်နိုင်သည်။"),
        ("Volume Discount & Gold \"Save\"", "Sub Total, Volume Disc Amount (2%), Total နှင့် Remarks (optional) စစ်ဆေးပြီး Gold Save ခလုတ်ကိုနှိပ်ပါ။"),
    ], start_y=2.28, card_h=1.06, gap=1.20)
    sx, sy, sw = add_phone_frame(s5, "← Plan Sale Order            🗑", active_bottom_tab=None)
    # Header Card
    add_rect(s5, sx + 0.14, sy + 0.06, sw - 0.28, 0.72, WHITE, border_color=BORDER)
    add_text(s5, sx + 0.24, sy + 0.11, sw - 0.48, 0.21, "SR : Aung Kyaw", size=8.4, bold=True)
    add_text(s5, sx + 0.24, sy + 0.31, sw - 0.48, 0.21, "Customer : Shwe Pyi Tan Mart", size=8.1, color=MUTED)
    add_text(s5, sx + 0.24, sy + 0.51, sw - 0.48, 0.21, "Ship To : No. 45, Insein Rd, Hlaing", size=7.9, color=MUTED)

    # Table + Footer Card
    add_rect(s5, sx + 0.14, sy + 0.86, sw - 0.28, 2.68, WHITE, border_color=BORDER)
    add_rect(s5, sx + 0.14, sy + 0.86, sw - 0.28, 0.28, RGBColor(0xE7, 0xEF, 0xEA), rounded=False)
    add_text(s5, sx + 0.18, sy + 0.90, sw - 0.36, 0.22, "Item             Qty   Price  Disc  Tax   Amount", size=7.2, bold=True, color=INK)
    # Row 1 (highlighted, with Line 5% discount + Tax 5%)
    add_rect(s5, sx + 0.16, sy + 1.16, sw - 0.32, 0.36, GREEN_SOFT, rounded=False)
    add_text(s5, sx + 0.18, sy + 1.21, sw - 0.36, 0.26, "Coffee Mix 30s  10   3,800  5.0  5%   37,905", size=7.2, bold=True, color=INK)
    # Row 2
    add_text(s5, sx + 0.18, sy + 1.59, sw - 0.36, 0.24, "Green Tea Pack   5   3,000  0.0  0.0  15,000", size=7.2, color=INK)
    # Row 3 FOC (from Qty promo)
    add_text(s5, sx + 0.18, sy + 1.88, sw - 0.36, 0.24, "Cup [FOC]        2       0  0.0  0.0       0", size=7.2, bold=True, color=GREEN)

    # Footer Summary (with Volume 2% discount)
    add_text(s5, sx + 0.22, sy + 2.24, sw - 0.44, 0.21, "Sub Total                               52,905 Ks", size=8.0)
    add_text(s5, sx + 0.22, sy + 2.46, sw - 0.44, 0.21, "Volume Disc Amount (2%)                   1,058 Ks", size=7.6, bold=True, color=RGBColor(0x67, 0x3A, 0xB7))
    add_text(s5, sx + 0.22, sy + 2.71, sw - 0.44, 0.23, "Total                                   51,847 Ks", size=8.8, bold=True, color=INK)
    add_rect(s5, sx + 0.22, sy + 3.01, sw - 0.44, 0.42, RGBColor(0xF0, 0xF2, 0xF1), border_color=RGBColor(0xE4, 0xE8, 0xE6))
    add_text(s5, sx + 0.30, sy + 3.10, sw - 0.60, 0.24, "Remarks (optional)", size=8.0, color=RGBColor(0x9A, 0xA2, 0x9F))

    # White bottom Save bar with Gold RoundedButton
    add_rect(s5, sx, sy + 3.63, sw, 0.50, WHITE, border_color=BORDER, rounded=False)
    add_rect(s5, sx + 0.16, sy + 3.69, sw - 0.32, 0.38, GOLD, border_color=RGBColor(0xC6, 0x8A, 0x1D), border_pt=1.0)
    add_text(s5, sx + 0.16, sy + 3.76, sw - 0.32, 0.24, "Save", size=10.5, bold=True, color=RGBColor(0x16, 0x10, 0x04), align=PP_ALIGN.CENTER)
    add_hand_badge(s5, 11.45, 4.18, "Tap to Edit")
    add_notes(s5, "All 3 app promotion types included (PromoType.qty, PromoType.line, PromoType.vol): Qty -> Cup [FOC] free item, Line (5%) -> Disc column 5.0, Volume (2%) -> Volume Disc Amount (2%) in footer, plus Tax 5% Excl. In CALL tab, users can tap -/+ or long-press the qty stepper to open the 'Enter quantity' dialog. In Cart, tap row to edit Price/Qty or long-press to remove.")

    # ---------------- SLIDE 6: POST-CALL (EXACT Flutter PostCallScreen) ----------------
    s6 = prs.slides.add_slide(blank)
    set_bg(s6, BG_SUNRISE)
    add_fade_transition(s6)
    add_header(s6, 5, "✅ AT THE SHOP (STEP 3)", "Post-Call: Status, Edit Order & Confirm", "Order Save ပြီးနောက် POST-CALL tab တွင် Customer Status ရွေးချယ်ပြီး Order ပြန်ပြင် (သို့) Confirm လုပ်ခြင်း")
    add_step_cards(s6, [
        ("Select Customer Status", "POST-CALL tab ရှိ Customer Status card တွင် Active (သို့) Non-Active ကို ရွေးချယ်သတ်မှတ်ပါ။"),
        ("Edit Order → CALL Tab → Update Order", "Edit Order နှိပ် → Editing Order banner ပါသော CALL tab တွင် Qty ပြင် → Cart (Edit Plan Order) မှ Gold \"Update Order\" နှိပ်ပါ။"),
        ("Tap Gold \"Confirm\" Button", "Confirm ခလုတ်နှိပ်ပြီး ဆိုင်အလည်အပတ်ခရီးစဉ်ကို အပြီးသတ်ကာ PRE-CALL သို့ ပြန်ရောက်ပါမည်။"),
    ], start_y=2.28, card_h=1.18, gap=1.34)
    # Note box below step cards
    add_rect(s6, 0.55, 6.32, 6.7, 0.68, RGBColor(0xFF, 0xF8, 0xE7), border_color=GOLD, border_pt=1.2)
    add_rect(s6, 0.55, 6.32, 0.08, 0.68, GOLD, rounded=False)
    add_text(s6, 0.75, 6.42, 6.35, 0.48, "Note: Confirm နှိပ်ပြီးပါက (သို့) Server သို့ Sync လုပ်ပြီးပါက အဆိုပါ Order ကို ပြန်လည်ပြင်ဆင် (Edit) လုပ်၍ မရတော့ပါ။", size=10.2, bold=True, color=RGBColor(0x5A, 0x43, 0x0D), font=FONT_MM)
    sx, sy, sw = add_phone_frame(s6, "Sale Management          📷  🔍", active_bottom_tab=0, show_plan_tabs=2, sync_badge=2)
    # Override locked tabs appearance: PRE-CALL & CALL are locked on Post-Call
    add_rect(s6, sx, sy - 0.42, sw, 0.34, WHITE, border_color=BORDER, border_pt=0.75, rounded=False)
    tw = sw / 3.0
    for idx, (tn, is_a) in enumerate([("🔒 PRE-CALL", False), ("🔒 CALL", False), ("POST-CALL", True)]):
        add_text(s6, sx + idx * tw, sy - 0.37, tw, 0.24, tn, size=7.6, bold=is_a, color=GREEN if is_a else RGBColor(0xBD, 0xBD, 0xBD), align=PP_ALIGN.CENTER)
        if is_a:
            add_rect(s6, sx + idx * tw + 0.08, sy - 0.11, tw - 0.16, 0.04, RGBColor(0x06, 0xD6, 0xA0), rounded=False)

    # Top white Customer strip
    add_rect(s6, sx, sy + 0.02, sw, 0.44, WHITE, rounded=False)
    add_text(s6, sx + 0.18, sy + 0.12, 0.90, 0.24, "Customer :", size=8.5, bold=True, color=MUTED)
    add_text(s6, sx + 1.02, sy + 0.12, sw - 1.18, 0.24, "Shwe Pyi Tan Mart", size=9.8, bold=True, color=INK)

    # Customer Status card
    add_rect(s6, sx + 0.14, sy + 0.58, sw - 0.28, 1.12, WHITE, border_color=BORDER)
    add_text(s6, sx + 0.14, sy + 0.72, sw - 0.28, 0.28, "Customer Status", size=10.5, bold=True, color=INK, align=PP_ALIGN.CENTER)
    # Active (selected) pill
    add_rect(s6, sx + 0.30, sy + 1.12, 1.24, 0.38, GREEN, rounded=True)
    add_text(s6, sx + 0.30, sy + 1.18, 1.24, 0.26, "✓ Active", size=9.2, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    # Non-Active pill
    add_rect(s6, sx + 1.66, sy + 1.12, 1.42, 0.38, RGBColor(0xEE, 0xEE, 0xEE), rounded=True)
    add_text(s6, sx + 1.66, sy + 1.18, 1.42, 0.26, "✕ Non-Active", size=9.0, bold=True, color=INK, align=PP_ALIGN.CENTER)

    # Edit Order OutlinedButton
    add_rect(s6, sx + 0.14, sy + 1.84, sw - 0.28, 0.44, GREEN_SOFT, border_color=RGBColor(0x2B, 0x9A, 0x58), border_pt=1.2)
    add_text(s6, sx + 0.14, sy + 1.93, sw - 0.28, 0.26, "✎  Edit Order", size=10, bold=True, color=GREEN_DARK, align=PP_ALIGN.CENTER)

    # Gold Confirm RoundedButton
    add_rect(s6, sx + 0.14, sy + 2.40, sw - 0.28, 0.46, GOLD, border_color=RGBColor(0xC6, 0x8A, 0x1D), border_pt=1.0)
    add_text(s6, sx + 0.14, sy + 2.49, sw - 0.28, 0.28, "Confirm", size=10.5, bold=True, color=RGBColor(0x16, 0x10, 0x04), align=PP_ALIGN.CENTER)
    add_hand_badge(s6, 11.45, 5.56, "Tap Confirm")
    add_notes(s6, "Exact replica of PostCallScreen (post_call.dart) + Edit Order flow: Tap Edit Order -> CALL tab with green 'Editing Order: SO-2026-001' + Cancel banner -> update Qty 10->12 -> Cart ('Edit Plan Order') -> recalculated Sub Total 60,486 Ks / Vol Disc 1,210 Ks / Total 59,276 Ks -> Gold 'Update Order' button -> back to POST-CALL -> Gold Confirm.")

    # ---------------- SLIDE 7: PHONE SALE (EXACT Flutter PhoneSaleScreen) ----------------
    s7 = prs.slides.add_slide(blank)
    set_bg(s7, BG_AFTERNOON)
    add_fade_transition(s7)
    add_header(s7, 6, "📞 AFTERNOON INCOMING CALL", "Phone Sale: Direct Order by Phone Call", "ဆိုင်မှ ဖုန်းဆက်မှာယူလာပါက Phone Sale tab မှတဆင့် ချက်ချင်း Order တင်ခြင်း")

    # Incoming call banner above steps
    add_rect(s7, 0.55, 2.26, 6.7, 0.72, GREEN_DARK, rounded=True)
    add_text(s7, 0.75, 2.42, 6.3, 0.4, "📲 Incoming Call: Daw Mya Store (ဒေါ်မြ စတိုး) — Connected ✓", size=12.5, bold=True, color=WHITE, font=FONT_MM)

    add_step_cards(s7, [
        ("Select Customer (Phone Customers)", "Customer field နှိပ် → Phone Customers list မှ Daw Mya Store ကို ရွေးချယ်ပါ။"),
        ("Tap \"+\" to Add Products", "Search ရှာ (သို့) Product card မှ (– / +) ဖြင့် Qty တိုးထည့်ပါ။"),
        ("Long-Press Qty to Type & Open Cart", "Qty ကို ဖိထား (Long-press) ၍ Enter quantity dialog တွင် တိုက်ရိုက်ရိုက်ထည့်ပြီး OK → Cart icon ကိုနှိပ်ပါ။"),
        ("Review Cart & Tap Gold \"Save\"", "Phone Sale Order (Cart) တွင် Sub Total, Volume Disc (2%), Total စစ်ဆေးပြီး Gold Save နှိပ်ပါ။"),
    ], start_y=3.08, card_h=0.92, gap=1.02)

    sx, sy, sw = add_phone_frame(s7, "Phone Sale              🔍  🛒", active_bottom_tab=1, sync_badge=2)
    # Exact CustomerSelectionField
    add_rect(s7, sx + 0.14, sy + 0.10, sw - 0.28, 0.64, WHITE, border_color=RGBColor(0xE4, 0xE8, 0xE6), border_pt=1.2)
    add_rect(s7, sx + 0.24, sy + 0.22, 0.38, 0.38, GREEN_SOFT, rounded=True)
    add_text(s7, sx + 0.24, sy + 0.27, 0.38, 0.26, "👤", size=10.5, color=RGBColor(0x2B, 0x9A, 0x58), align=PP_ALIGN.CENTER)
    add_text(s7, sx + 0.72, sy + 0.18, sw - 1.15, 0.20, "Customer", size=8.2, bold=True, color=MUTED)
    add_text(s7, sx + 0.72, sy + 0.38, sw - 1.15, 0.26, "Daw Mya Store", size=10.5, bold=True, color=INK)
    add_text(s7, sx + sw - 0.46, sy + 0.29, 0.26, 0.26, "⌄", size=12, bold=True, color=RGBColor(0x2B, 0x9A, 0x58), align=PP_ALIGN.CENTER)

    add_text(s7, sx + 0.16, sy + 0.86, sw - 0.32, 0.26, "Products", size=11, bold=True, color=INK)

    # Product Card 1
    add_rect(s7, sx + 0.14, sy + 1.18, sw - 0.28, 1.10, WHITE, border_color=RGBColor(0xA8, 0xE5, 0xD8), border_pt=1.2)
    add_text(s7, sx + 0.24, sy + 1.26, sw - 0.48, 0.24, "Milk Tea Box (24s)", size=10, bold=True, color=INK)
    add_text(s7, sx + 0.24, sy + 1.50, sw - 0.48, 0.20, "MT-024    Stock 80", size=8.0, color=RGBColor(0x00, 0x96, 0x88))
    add_rect(s7, sx + 0.24, sy + 1.72, 0.88, 0.18, RGBColor(0xED, 0xE7, 0xF6), rounded=True)
    add_text(s7, sx + 0.24, sy + 1.72, 0.88, 0.18, "Volume (2%)", size=7.0, bold=True, color=RGBColor(0x67, 0x3A, 0xB7), align=PP_ALIGN.CENTER)
    add_text(s7, sx + 0.24, sy + 1.98, 1.4, 0.22, "8,500 Ks", size=10.5, bold=True, color=GREEN_DARK)
    add_rect(s7, sx + sw - 1.14, sy + 1.94, 0.90, 0.28, BG_GREY, rounded=True)
    add_text(s7, sx + sw - 1.14, sy + 1.97, 0.90, 0.22, "−   6   +", size=9.2, bold=True, color=GREEN_DARK, align=PP_ALIGN.CENTER)

    # Product Card 2
    add_rect(s7, sx + 0.14, sy + 2.38, sw - 0.28, 0.94, WHITE, border_color=RGBColor(0xA8, 0xE5, 0xD8), border_pt=1.2)
    add_text(s7, sx + 0.24, sy + 2.46, sw - 0.48, 0.24, "Biscuit Tin 500g", size=10, bold=True, color=INK)
    add_text(s7, sx + 0.24, sy + 2.70, sw - 0.48, 0.20, "BT-500    Stock 64", size=8.0, color=RGBColor(0x00, 0x96, 0x88))
    add_text(s7, sx + 0.24, sy + 2.98, 1.4, 0.22, "6,000 Ks", size=10.5, bold=True, color=GREEN_DARK)
    add_rect(s7, sx + sw - 1.14, sy + 2.94, 0.90, 0.28, BG_GREY, rounded=True)
    add_text(s7, sx + sw - 1.14, sy + 2.97, 0.90, 0.22, "−   3   +", size=9.2, bold=True, color=GREEN_DARK, align=PP_ALIGN.CENTER)

    add_hand_badge(s7, 11.45, 2.38, "Tap Cart 🛒")
    add_notes(s7, "Exact replica of PhoneSaleScreen (phone.dart): CustomerSelectionField opens Phone Customers list, then shows Products with Stock/Volume tags and -/+ stepper, and Search + Cart icon (with red badge) in AppBar. Opening Cart goes to Phone Sale Order with Sub Total 69,000 Ks, Vol Disc 1,380 Ks, Total 67,620 Ks, and Gold Save button.")

    # ---------------- SLIDE 8: EVENING SYNC ----------------
    s8 = prs.slides.add_slide(blank)
    set_bg(s8, BG_SUNSET)
    add_fade_transition(s8)
    add_header(s8, 7, "🌇 EVENING DATA SYNC", "Data Sync: Upload Orders & Display Photos", "ညနေပိုင်း အရောင်းပြီးဆုံးချိန်တွင် တစ်နေ့တာ Order များနှင့် Display ပုံများကို Server သို့ Upload တင်ခြင်း")
    add_step_cards(s8, [
        ("Check Sync Badge Count", "Sync tab တွင် Server သို့ မတင်ရသေးသော Order နှင့် Display ပုံအရေအတွက် ပြနေမည်။"),
        ("Upload Sale Orders (SO တင်မည်။)", "Plan Sale နှင့် Phone Sale Order များအားလုံးကို Upload နှိပ်၍ ရုံးချုပ် Server သို့ ပေးပို့ပါ။"),
        ("Upload Display Photos (Display ပုံ တင်မည်။)", "Display ဓာတ်ပုံများ Upload တင်ပြီးပါက Count 0 ဖြစ်သွားပြီး Data အားလုံး Sync ပြီးပါပြီ။"),
    ], start_y=2.28, card_h=1.18, gap=1.34)
    # Note box below step cards
    add_rect(s8, 0.55, 6.32, 6.7, 0.68, RGBColor(0xFF, 0xF8, 0xE7), border_color=GOLD, border_pt=1.2)
    add_rect(s8, 0.55, 6.32, 0.08, 0.68, GOLD, rounded=False)
    add_text(s8, 0.75, 6.42, 6.35, 0.48, "Note: Order Edit Mode ဖြစ်နေပါက Sync လုပ်၍ မရပါ။ Sync မတင်ခင် Edit ကို အပြီးသတ် Save လုပ်ခြင်း (သို့) Cancel လုပ်ပေးပါ။", size=10.2, bold=True, color=RGBColor(0x5A, 0x43, 0x0D), font=FONT_MM)
    sx, sy, sw = add_phone_frame(s8, "Sync", active_bottom_tab=2, sync_badge=0)
    # Card 1: SO တင်မည်။
    add_rect(s8, sx + 0.14, sy + 0.16, sw - 0.28, 1.24, WHITE, border_color=BORDER, border_pt=1.2)
    add_text(s8, sx + 0.18, sy + 0.26, sw - 0.36, 0.32, "SO တင်မည်။", size=12, bold=True, color=GREEN_DARK, align=PP_ALIGN.CENTER, font=FONT_MM)
    add_rect(s8, sx + 0.14, sy + 0.64, sw - 0.28, 0.02, BORDER, rounded=False)
    c1 = s8.shapes.add_shape(MSO_SHAPE.OVAL, Inches(sx + 0.28), Inches(sy + 0.78), Inches(0.48), Inches(0.48))
    c1.fill.solid()
    c1.fill.fore_color.rgb = GREEN_SOFT
    c1.line.fill.background()
    add_text(s8, sx + 0.28, sy + 0.88, 0.48, 0.28, "0", size=11, bold=True, color=GREEN_DARK, align=PP_ALIGN.CENTER)
    add_rect(s8, sx + 0.90, sy + 0.80, sw - 1.18, 0.44, GOLD, border_color=RGBColor(0xC6, 0x8A, 0x1D), border_pt=1.0)
    add_text(s8, sx + 0.90, sy + 0.89, sw - 1.18, 0.26, "Upload", size=10.5, bold=True, color=RGBColor(0x16, 0x10, 0x04), align=PP_ALIGN.CENTER)

    # Card 2: Display ပုံ တင်မည်။
    add_rect(s8, sx + 0.14, sy + 1.56, sw - 0.28, 1.24, WHITE, border_color=BORDER, border_pt=1.2)
    add_text(s8, sx + 0.18, sy + 1.66, sw - 0.36, 0.32, "Display ပုံ တင်မည်။", size=12, bold=True, color=GREEN_DARK, align=PP_ALIGN.CENTER, font=FONT_MM)
    add_rect(s8, sx + 0.14, sy + 2.04, sw - 0.28, 0.02, BORDER, rounded=False)
    c2 = s8.shapes.add_shape(MSO_SHAPE.OVAL, Inches(sx + 0.28), Inches(sy + 2.18), Inches(0.48), Inches(0.48))
    c2.fill.solid()
    c2.fill.fore_color.rgb = GREEN_SOFT
    c2.line.fill.background()
    add_text(s8, sx + 0.28, sy + 2.28, 0.48, 0.28, "0", size=11, bold=True, color=GREEN_DARK, align=PP_ALIGN.CENTER)
    add_rect(s8, sx + 0.90, sy + 2.20, sw - 1.18, 0.44, GOLD, border_color=RGBColor(0xC6, 0x8A, 0x1D), border_pt=1.0)
    add_text(s8, sx + 0.90, sy + 2.29, sw - 1.18, 0.26, "Upload", size=10.5, bold=True, color=RGBColor(0x16, 0x10, 0x04), align=PP_ALIGN.CENTER)

    # Success Snackbar
    add_rect(s8, sx + 0.12, sy + 3.55, sw - 0.24, 0.36, RGBColor(0x2B, 0x9A, 0x3A), rounded=True)
    add_text(s8, sx + 0.18, sy + 3.62, sw - 0.36, 0.24, "Your displays have been synced successfully!", size=7.6, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_hand_badge(s8, 11.45, 3.74, "Tap Upload")
    add_notes(s8, "Exact replica of lib/src/screen/basic/sync.dart: Two white cards ('SO တင်မည်။' and 'Display ပုံ တင်မည်။'), each with divider, CircleAvatar count badge (#DAF8DE), Gold Gradient Upload RoundedButton, and green success snackbar.")

    # ---------------- SLIDE 9: GENERAL & EVENING LOGOUT (EXACT Flutter SettingScreen) ----------------
    s9 = prs.slides.add_slide(blank)
    set_bg(s9, BG_EVENING)
    add_fade_transition(s9)
    add_header(s9, 8, "🌙 END OF THE DAY", "General Screen & Logout", "တစ်နေ့တာ လုပ်ငန်းများ အောင်မြင်စွာ ပြီးဆုံးပြီး General tab မှတဆင့် Logout ထွက်ခြင်း", dark=True)

    gen_step_cards = [
        ("1. Profile", "Profile details နှင့် Discount Tabs"),
        ("2. Download", "DOWNLOAD PROMOTION ခလုတ်"),
        ("3. Order Lists", "All/Phone/Plan, Search, Edit & Print"),
        ("3.1 Edit Phone Sale", "Edit နှိပ် → Qty ပြင် → Cart → Update"),
        ("3.2 Voucher Screen", "Print Voucher နှိပ် → Voucher → Print"),
        ("4. Post Call Lists", "Post No နှင့် CHECK IN / CHECK OUT"),
        ("5. Reject Lists", "Created Date, Customer နှင့် Reason"),
        ("6. Printer", "Select Printer (Refresh / Connect)"),
        ("7. Products", "Stock, Tax tag နှင့် Zone Price"),
        ("8. Logout", "Auto-Sync လုပ်ပြီး Confirm ထွက်ရန်"),
    ]
    for i, (en_t, mm_d) in enumerate(gen_step_cards):
        col = i % 2
        row = i // 2
        gx = 0.55 + col * 3.45
        gy = 2.22 + row * 0.60
        is_logout_card = (i == 9)
        bd = RED if is_logout_card else BORDER
        add_rect(s9, gx, gy, 3.25, 0.53, RGBColor(0x1E, 0x4B, 0x3B), border_color=bd, border_pt=1.2)
        add_text(s9, gx + 0.12, gy + 0.05, 3.0, 0.22, en_t, size=10.2, bold=True, color=RGBColor(0xFF, 0x8A, 0x80) if is_logout_card else GOLD)
        add_text(s9, gx + 0.12, gy + 0.26, 3.0, 0.22, mm_d, size=8.6, color=RGBColor(0xD5, 0xE9, 0xDF), font=FONT_MM)

    # Logout Behavior & Note Box
    add_rect(s9, 0.55, 5.26, 6.70, 1.56, RGBColor(0x1A, 0x43, 0x35), border_color=GOLD, border_pt=1.3)
    add_rect(s9, 0.55, 5.26, 0.09, 1.56, GOLD)
    add_text(s9, 0.74, 5.34, 6.35, 0.28, "🔒 Logout ထွက်ချိန် လုပ်ဆောင်သွားသော အချက်များ", size=11, bold=True, color=GOLD, font=FONT_MM)
    add_text(
        s9, 0.74, 5.62, 6.35, 0.74,
        "• Order Edit Mode ဖြစ်နေပါက Logout မရပါ (Save / Cancel အရင်လုပ်ရန်)\n"
        "• လက်ရှိဆိုင်၏ POST Call မပြီးသေးပါက Logout မရပါ (Confirm အရင်လုပ်ရန်)\n"
        "• Post Call အချက်အလက်များကို Server သို့ Auto-Sync လုပ်ပြီးမှ Login screen သို့ ပြန်ထွက်ပေးသည်",
        size=9.1, color=RGBColor(0xE8, 0xF5, 0xEE), font=FONT_MM
    )
    add_text(
        s9, 0.74, 6.40, 6.35, 0.34,
        "⚠️ Note: Logout ထွက်ရန်အတွက် Order များနှင့် Display ပုံများအားလုံးကို Sync အရင်လုပ်ပေးရပါမည်။",
        size=9.3, bold=True, color=RGBColor(0xFF, 0xD1, 0x66), font=FONT_MM
    )

    sx, sy, sw = add_phone_frame(s9, "General", active_bottom_tab=3)
    gen_items = [
        ("Profile", False),
        ("Download", False),
        ("Order Lists", False),
        ("Post Call Lists", False),
        ("Reject Lists", False),
        ("Printer", False),
        ("Products", False),
        ("Logout", True),
    ]
    for idx, (label, is_logout) in enumerate(gen_items):
        iy = sy + 0.08 + idx * 0.455
        bd = RGBColor(0xED, 0x3F, 0x27) if is_logout else BORDER
        bg = RGBColor(0xFF, 0xF2, 0xF0) if is_logout else WHITE
        add_rect(s9, sx + 0.14, iy, sw - 0.28, 0.38, bg, border_color=bd, border_pt=1.0)
        dot_c = RGBColor(0xFD, 0xE2, 0xDF) if is_logout else GREEN_SOFT
        dot = s9.shapes.add_shape(MSO_SHAPE.OVAL, Inches(sx + 0.24), Inches(iy + 0.06), Inches(0.26), Inches(0.26))
        dot.fill.solid()
        dot.fill.fore_color.rgb = dot_c
        dot.line.fill.background()
        tc = RGBColor(0xED, 0x3F, 0x27) if is_logout else INK
        add_text(s9, sx + 0.58, iy + 0.07, sw - 1.1, 0.24, label, size=9.2, bold=True, color=tc)
        if not is_logout:
            add_text(s9, sx + sw - 0.44, iy + 0.07, 0.22, 0.24, "›", size=10.5, bold=True, color=MUTED, align=PP_ALIGN.RIGHT)
    add_hand_badge(s9, 11.45, 6.18, "Tap Logout")
    add_notes(s9, "Exact replica of lib/src/screen/basic/setting.dart (General tab): Profile, Download, Order Lists, Post Call Lists, Reject Lists, Printer, Products, and Logout. Tapping Logout opens 'Confirm Logout' dialog and auto-syncs Post Calls before returning to Login.")

    prs.save(output_path)
    print(f"Saved PowerPoint successfully to: {output_path}")


if __name__ == "__main__":
    out_dir = os.path.dirname(os.path.abspath(__file__))
    build_presentation(os.path.join(out_dir, "Mobile_SR_Day_in_the_Life.pptx"))
