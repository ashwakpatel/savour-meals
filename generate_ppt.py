"""
Generate a professional PowerPoint presentation for the Savour Meals project.
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

# ─── Constants ───────────────────────────────────────────────────────────────
SLIDE_WIDTH = Inches(13.333)
SLIDE_HEIGHT = Inches(7.5)

# Color Palette — Professional dark theme
BG_DARK    = RGBColor(0x0F, 0x17, 0x2A)   # Deep navy
BG_CARD    = RGBColor(0x1A, 0x25, 0x3C)   # Card background
ACCENT1    = RGBColor(0x3B, 0x82, 0xF6)   # Vivid blue
ACCENT2    = RGBColor(0x10, 0xB9, 0x81)   # Emerald green
ACCENT3    = RGBColor(0xF5, 0x9E, 0x0B)   # Amber
ACCENT4    = RGBColor(0xEF, 0x44, 0x44)   # Red
WHITE      = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_GRAY = RGBColor(0xCB, 0xD5, 0xE1)
MID_GRAY   = RGBColor(0x94, 0xA3, 0xB8)
DARK_TEXT   = RGBColor(0x1E, 0x29, 0x3B)

prs = Presentation()
prs.slide_width = SLIDE_WIDTH
prs.slide_height = SLIDE_HEIGHT


# ─── Helper Functions ────────────────────────────────────────────────────────

def add_bg(slide, color=BG_DARK):
    """Fill slide background with solid color."""
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color

def add_shape(slide, left, top, width, height, fill_color, border_color=None, corner_radius=None):
    """Add a rounded rectangle shape."""
    shape = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if border_color:
        shape.line.color.rgb = border_color
        shape.line.width = Pt(1.5)
    else:
        shape.line.fill.background()
    return shape

def add_text(slide, left, top, width, height, text, font_size=18, color=WHITE,
             bold=False, alignment=PP_ALIGN.LEFT, font_name="Calibri"):
    """Add a text box to the slide."""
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

def add_multiline(slide, left, top, width, height, lines, font_size=16,
                  color=LIGHT_GRAY, bold=False, line_spacing=1.5, bullet=False):
    """Add a text box with multiple paragraphs."""
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True

    for i, line in enumerate(lines):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        prefix = "•  " if bullet else ""
        p.text = prefix + line
        p.font.size = Pt(font_size)
        p.font.color.rgb = color
        p.font.bold = bold
        p.font.name = "Calibri"
        p.space_after = Pt(font_size * 0.6)
    return txBox

def add_accent_line(slide, left, top, width, color=ACCENT1):
    """Add a thin accent line."""
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, left, top, width, Pt(4)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    return shape

def add_icon_circle(slide, left, top, size, fill_color, text, text_size=20):
    """Add a circle with centered text (icon placeholder)."""
    shape = slide.shapes.add_shape(
        MSO_SHAPE.OVAL, left, top, size, size
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    shape.line.fill.background()
    tf = shape.text_frame
    tf.word_wrap = False
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(text_size)
    p.font.color.rgb = WHITE
    p.font.bold = True
    p.font.name = "Calibri"
    p.alignment = PP_ALIGN.CENTER
    tf.paragraphs[0].space_before = Pt(0)
    return shape

def add_section_header(slide, title, subtitle=""):
    """Standard section header with accent line."""
    add_accent_line(slide, Inches(0.8), Inches(0.7), Inches(2), ACCENT1)
    add_text(slide, Inches(0.8), Inches(0.9), Inches(11), Inches(0.9),
             title, font_size=36, color=WHITE, bold=True)
    if subtitle:
        add_text(slide, Inches(0.8), Inches(1.7), Inches(11), Inches(0.5),
                 subtitle, font_size=16, color=MID_GRAY)

def add_slide_number(slide, num, total=13):
    """Add discrete slide number at bottom right."""
    add_text(slide, Inches(11.5), Inches(6.9), Inches(1.5), Inches(0.4),
             f"{num} / {total}", font_size=11, color=MID_GRAY,
             alignment=PP_ALIGN.RIGHT)


# ═══════════════════════════════════════════════════════════════════════════════
#  SLIDE 1: Title Slide
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank layout
add_bg(slide)

# Decorative gradient bar at top
bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, SLIDE_WIDTH, Inches(0.08))
bar.fill.solid()
bar.fill.fore_color.rgb = ACCENT1
bar.line.fill.background()

# Decorative circles
add_icon_circle(slide, Inches(10.5), Inches(1.0), Inches(2.5), RGBColor(0x1E, 0x3A, 0x5F), "🍽️", 60)
add_icon_circle(slide, Inches(11.2), Inches(3.8), Inches(1.5), RGBColor(0x14, 0x4D, 0x3E), "🤝", 36)

# Title
add_accent_line(slide, Inches(1), Inches(2.0), Inches(3), ACCENT2)
add_text(slide, Inches(1), Inches(2.3), Inches(9), Inches(1.2),
         "SAVOUR MEALS", font_size=54, color=WHITE, bold=True)
add_text(slide, Inches(1), Inches(3.4), Inches(9), Inches(0.8),
         "Connecting Surplus Food with Those in Need", font_size=24, color=ACCENT2)
add_text(slide, Inches(1), Inches(4.3), Inches(9), Inches(0.6),
         "A Full-Stack MERN Application for Food Donation Management", font_size=16, color=MID_GRAY)

# Info cards at bottom
add_shape(slide, Inches(1), Inches(5.5), Inches(3), Inches(0.9), BG_CARD, ACCENT1)
add_text(slide, Inches(1.2), Inches(5.6), Inches(2.6), Inches(0.35),
         "TECH STACK", font_size=11, color=ACCENT1, bold=True)
add_text(slide, Inches(1.2), Inches(5.9), Inches(2.6), Inches(0.35),
         "MongoDB • Express • React • Node.js", font_size=13, color=LIGHT_GRAY)

add_shape(slide, Inches(4.5), Inches(5.5), Inches(2.5), Inches(0.9), BG_CARD, ACCENT2)
add_text(slide, Inches(4.7), Inches(5.6), Inches(2.1), Inches(0.35),
         "METHODOLOGY", font_size=11, color=ACCENT2, bold=True)
add_text(slide, Inches(4.7), Inches(5.9), Inches(2.1), Inches(0.35),
         "Agile Scrum (3 Sprints)", font_size=13, color=LIGHT_GRAY)

add_slide_number(slide, 1)


# ═══════════════════════════════════════════════════════════════════════════════
#  SLIDE 2: Problem Statement & Objective
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_section_header(slide, "Problem Statement & Objective")

# Problem side
add_shape(slide, Inches(0.8), Inches(2.3), Inches(5.5), Inches(4.5), BG_CARD, ACCENT4)
add_icon_circle(slide, Inches(1.1), Inches(2.6), Inches(0.7), ACCENT4, "⚠", 24)
add_text(slide, Inches(2.0), Inches(2.65), Inches(4), Inches(0.4),
         "THE PROBLEM", font_size=18, color=ACCENT4, bold=True)
add_multiline(slide, Inches(1.2), Inches(3.5), Inches(4.8), Inches(3),
              ["Millions of tonnes of food are wasted daily while communities go hungry",
               "No efficient platform to bridge the gap between food surplus and food scarcity",
               "Lack of real-time coordination between donors, NGOs, and delivery volunteers",
               "No secure verification mechanism for food pickup and delivery"],
              font_size=14, bullet=True)

# Solution side
add_shape(slide, Inches(6.8), Inches(2.3), Inches(5.7), Inches(4.5), BG_CARD, ACCENT2)
add_icon_circle(slide, Inches(7.1), Inches(2.6), Inches(0.7), ACCENT2, "✓", 24)
add_text(slide, Inches(8.0), Inches(2.65), Inches(4), Inches(0.4),
         "OUR SOLUTION", font_size=18, color=ACCENT2, bold=True)
add_multiline(slide, Inches(7.2), Inches(3.5), Inches(5), Inches(3),
              ["Savour Meals — a web platform connecting donors, NGOs, & volunteers",
               "Role-based dashboards for streamlined food donation lifecycle",
               "Real-time GPS tracking & map integration for pickup coordination",
               "OTP-based secure verification for food handoffs at every stage"],
              font_size=14, bullet=True)

add_slide_number(slide, 2)


# ═══════════════════════════════════════════════════════════════════════════════
#  SLIDE 3: Tech Stack — MERN
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_section_header(slide, "Technology Stack — MERN", "Full-stack JavaScript ecosystem")

cards = [
    ("M", "MongoDB", "NoSQL database storing data\nin flexible JSON-like documents.\nHosted on MongoDB Atlas (cloud).", ACCENT2),
    ("E", "Express.js", "Lightweight Node.js web framework.\nCreates RESTful API endpoints.\nHandles routing & middleware.", ACCENT1),
    ("R", "React.js", "Component-based UI library.\nBuilds interactive dashboards.\nClient-side routing with React Router.", ACCENT3),
    ("N", "Node.js", "JavaScript runtime for the server.\nExecutes backend logic.\nRuns Express + connects to MongoDB.", ACCENT4),
]

x_start = Inches(0.8)
for i, (letter, name, desc, color) in enumerate(cards):
    x = x_start + Inches(i * 3.1)
    add_shape(slide, x, Inches(2.4), Inches(2.8), Inches(4.2), BG_CARD, color)
    add_icon_circle(slide, x + Inches(0.9), Inches(2.7), Inches(1), color, letter, 36)
    add_text(slide, x + Inches(0.2), Inches(3.9), Inches(2.4), Inches(0.5),
             name, font_size=22, color=WHITE, bold=True, alignment=PP_ALIGN.CENTER)
    add_text(slide, x + Inches(0.2), Inches(4.5), Inches(2.4), Inches(2),
             desc, font_size=13, color=LIGHT_GRAY, alignment=PP_ALIGN.CENTER)

add_slide_number(slide, 3)


# ═══════════════════════════════════════════════════════════════════════════════
#  SLIDE 4: System Architecture
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_section_header(slide, "System Architecture", "Client-Server architecture with REST APIs")

# Client layer
add_shape(slide, Inches(0.5), Inches(2.5), Inches(3.8), Inches(4.3), BG_CARD, ACCENT1)
add_text(slide, Inches(0.7), Inches(2.6), Inches(3.4), Inches(0.4),
         "🖥️  FRONTEND (React)", font_size=16, color=ACCENT1, bold=True)
add_multiline(slide, Inches(0.7), Inches(3.2), Inches(3.4), Inches(3.5),
              ["React Components & Pages",
               "AuthContext (State Mgmt)",
               "Axios HTTP Client (api.js)",
               "React Router (Navigation)",
               "Leaflet Maps Integration",
               "Protected Route Guards"],
              font_size=13, bullet=True, color=LIGHT_GRAY)

# Arrow
add_text(slide, Inches(4.5), Inches(3.8), Inches(0.8), Inches(0.5),
         "⟷", font_size=30, color=ACCENT3, bold=True, alignment=PP_ALIGN.CENTER)
add_text(slide, Inches(4.2), Inches(4.3), Inches(1.5), Inches(0.4),
         "REST APIs\n(JSON)", font_size=11, color=MID_GRAY, alignment=PP_ALIGN.CENTER)

# Server layer
add_shape(slide, Inches(5.4), Inches(2.5), Inches(3.8), Inches(4.3), BG_CARD, ACCENT2)
add_text(slide, Inches(5.6), Inches(2.6), Inches(3.4), Inches(0.4),
         "⚙️  BACKEND (Express/Node)", font_size=16, color=ACCENT2, bold=True)
add_multiline(slide, Inches(5.6), Inches(3.2), Inches(3.4), Inches(3.5),
              ["4 Route Modules (16 APIs)",
               "4 Controllers (Business Logic)",
               "Auth Middleware (JWT verify)",
               "Role-Check Middleware",
               "Bcrypt Password Hashing",
               "OTP Generation"],
              font_size=13, bullet=True, color=LIGHT_GRAY)

# Arrow
add_text(slide, Inches(9.4), Inches(3.8), Inches(0.8), Inches(0.5),
         "⟷", font_size=30, color=ACCENT3, bold=True, alignment=PP_ALIGN.CENTER)

# DB + Services layer
add_shape(slide, Inches(10.2), Inches(2.5), Inches(2.7), Inches(2), BG_CARD, ACCENT3)
add_text(slide, Inches(10.4), Inches(2.6), Inches(2.3), Inches(0.4),
         "🗄️  DATABASE", font_size=14, color=ACCENT3, bold=True)
add_multiline(slide, Inches(10.4), Inches(3.1), Inches(2.3), Inches(1.2),
              ["MongoDB Atlas (Cloud)", "Mongoose ODM", "3 Schemas"],
              font_size=12, bullet=True, color=LIGHT_GRAY)

add_shape(slide, Inches(10.2), Inches(4.8), Inches(2.7), Inches(2), BG_CARD, ACCENT4)
add_text(slide, Inches(10.4), Inches(4.9), Inches(2.3), Inches(0.4),
         "📡  SERVICES", font_size=14, color=ACCENT4, bold=True)
add_multiline(slide, Inches(10.4), Inches(5.4), Inches(2.3), Inches(1.2),
              ["Firebase FCM (Push)", "Nodemailer (Email)", "Leaflet Maps"],
              font_size=12, bullet=True, color=LIGHT_GRAY)

add_slide_number(slide, 4)


# ═══════════════════════════════════════════════════════════════════════════════
#  SLIDE 5: Database Design (3 Schemas)
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_section_header(slide, "Database Design", "3 Mongoose schemas stored in MongoDB Atlas")

schemas = [
    ("User.js", ACCENT1, [
        "name, email, password (hashed)",
        "role: donor | ngo | volunteer | admin",
        "phone, location {coordinates}",
        "organizationName (NGO only)",
        "fcmToken (push notifications)",
        "isVerified, timestamps"
    ]),
    ("FoodDonation.js", ACCENT2, [
        "foodType, quantity, notes",
        "preparedAt, expiryTime",
        "pickupLocation {address, coords}",
        "donorId → User (reference)",
        "ngoId, volunteerId → User (refs)",
        "status: pending → accepted → delivered",
        "pickupOtp (6-digit)"
    ]),
    ("Delivery.js", ACCENT3, [
        "donationId → FoodDonation (ref)",
        "volunteerId → User (reference)",
        "deliveryAddress, currentLocation",
        "status: assigned → picked → delivered",
        "pickupOtp (4-digit)",
        "pickupTime, deliveryTime"
    ]),
]

for i, (name, color, fields) in enumerate(schemas):
    x = Inches(0.8 + i * 4.1)
    add_shape(slide, x, Inches(2.3), Inches(3.7), Inches(4.5), BG_CARD, color)
    add_icon_circle(slide, x + Inches(0.2), Inches(2.5), Inches(0.6), color, "📄", 18)
    add_text(slide, x + Inches(0.9), Inches(2.55), Inches(2.6), Inches(0.4),
             name, font_size=20, color=color, bold=True)
    add_multiline(slide, x + Inches(0.3), Inches(3.3), Inches(3.2), Inches(3.5),
                  fields, font_size=12, bullet=True, color=LIGHT_GRAY)

add_slide_number(slide, 5)


# ═══════════════════════════════════════════════════════════════════════════════
#  SLIDE 6: Backend API Overview (16 endpoints)
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_section_header(slide, "Backend API Overview", "16 RESTful endpoints across 4 route modules")

# Flow diagram at top
add_shape(slide, Inches(0.8), Inches(2.2), Inches(11.5), Inches(0.8), BG_CARD, ACCENT1)
add_text(slide, Inches(0.8), Inches(2.3), Inches(11.5), Inches(0.6),
         "    React Frontend  →  HTTP Request  →  Express Route  →  Middleware (JWT + Role)  →  Controller  →  MongoDB  →  JSON Response",
         font_size=14, color=ACCENT1, alignment=PP_ALIGN.CENTER)

# 4 Module cards
modules = [
    ("Auth APIs (3)", "/api/auth/*", ["POST /register", "POST /login", "GET /me"], ACCENT1),
    ("Food APIs (6)", "/api/food/*", ["POST /create", "GET /pending", "PUT /accept/:id", "PUT /reject/:id", "GET /donor", "PUT /status/:id"], ACCENT2),
    ("NGO APIs (3)", "/api/ngo/*", ["GET /requests", "POST /assign/:id", "GET /volunteers"], ACCENT3),
    ("Volunteer APIs (3)", "/api/volunteer/*", ["GET /tasks", "PUT /task/:id", "GET /history"], ACCENT4),
]

for i, (title, base, endpoints, color) in enumerate(modules):
    x = Inches(0.8 + i * 3.1)
    add_shape(slide, x, Inches(3.3), Inches(2.8), Inches(3.5), BG_CARD, color)
    add_text(slide, x + Inches(0.2), Inches(3.4), Inches(2.4), Inches(0.4),
             title, font_size=15, color=color, bold=True)
    add_text(slide, x + Inches(0.2), Inches(3.8), Inches(2.4), Inches(0.3),
             base, font_size=10, color=MID_GRAY)
    add_multiline(slide, x + Inches(0.2), Inches(4.2), Inches(2.4), Inches(2.4),
                  endpoints, font_size=11, bullet=True, color=LIGHT_GRAY)

add_slide_number(slide, 6)


# ═══════════════════════════════════════════════════════════════════════════════
#  SLIDE 7: Authentication & Security
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_section_header(slide, "Authentication & Security", "Multi-layered security architecture")

features = [
    ("🔐", "JWT Authentication", ACCENT1,
     ["Token issued on login/register (30-day expiry)",
      "Sent in Authorization header: Bearer <token>",
      "Middleware verifies token on every protected route",
      "Auto-logout on 401 via Axios response interceptor"]),
    ("🔑", "Bcrypt Password Hashing", ACCENT2,
     ["Pre-save hook in User schema",
      "10 salt rounds for strong hashing",
      "Passwords stored as irreversible hashes",
      "Verified with bcrypt.compare() on login"]),
    ("🛡️", "Role-Based Access Control", ACCENT3,
     ["4 roles: Donor, NGO, Volunteer, Admin",
      "roleCheck() middleware on every route",
      "Segregated dashboards per role",
      "Server-side enforcement — cannot bypass via UI"]),
    ("📱", "OTP Verification", ACCENT4,
     ["6-digit OTP for donor food pickup",
      "4-digit OTP for volunteer delivery",
      "Physical handoff verification",
      "Generated server-side with Math.random()"]),
]

for i, (icon, title, color, points) in enumerate(features):
    x = Inches(0.8 + i * 3.1)
    add_shape(slide, x, Inches(2.3), Inches(2.8), Inches(4.5), BG_CARD, color)
    add_icon_circle(slide, x + Inches(0.9), Inches(2.5), Inches(0.8), color, icon, 24)
    add_text(slide, x + Inches(0.2), Inches(3.5), Inches(2.4), Inches(0.4),
             title, font_size=14, color=color, bold=True, alignment=PP_ALIGN.CENTER)
    add_multiline(slide, x + Inches(0.2), Inches(4.1), Inches(2.4), Inches(2.5),
                  points, font_size=11, bullet=True, color=LIGHT_GRAY)

add_slide_number(slide, 7)


# ═══════════════════════════════════════════════════════════════════════════════
#  SLIDE 8: Food Donation Workflow
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_section_header(slide, "Food Donation Lifecycle", "End-to-end workflow from listing to delivery")

steps = [
    ("1", "Donor Creates\nDonation", "POST /api/food/create\n6-digit OTP generated\nNGOs notified (FCM + Email)", ACCENT1),
    ("2", "NGO Reviews &\nAccepts", "GET /api/food/pending\nPUT /api/food/accept/:id\nDonor notified via FCM", ACCENT2),
    ("3", "NGO Assigns\nVolunteer", "POST /api/ngo/assign/:id\n4-digit delivery OTP created\nDelivery record created", ACCENT3),
    ("4", "Volunteer Picks\nUp Food", "PUT /api/volunteer/task/:id\nEnters 6-digit OTP\nPhysical identity verification", ACCENT4),
    ("5", "Volunteer\nDelivers Food", "Status → delivered\nDelivery time recorded\nFull cycle complete", RGBColor(0x8B, 0x5C, 0xF6)),
]

for i, (num, title, desc, color) in enumerate(steps):
    x = Inches(0.5 + i * 2.5)
    add_shape(slide, x, Inches(2.5), Inches(2.2), Inches(4.2), BG_CARD, color)
    add_icon_circle(slide, x + Inches(0.7), Inches(2.7), Inches(0.7), color, num, 28)
    add_text(slide, x + Inches(0.15), Inches(3.6), Inches(1.9), Inches(0.7),
             title, font_size=14, color=WHITE, bold=True, alignment=PP_ALIGN.CENTER)
    add_text(slide, x + Inches(0.15), Inches(4.5), Inches(1.9), Inches(2),
             desc, font_size=10, color=LIGHT_GRAY, alignment=PP_ALIGN.CENTER)
    # Arrow between steps
    if i < 4:
        add_text(slide, x + Inches(2.15), Inches(4.0), Inches(0.4), Inches(0.5),
                 "→", font_size=24, color=MID_GRAY, alignment=PP_ALIGN.CENTER)

add_slide_number(slide, 8)


# ═══════════════════════════════════════════════════════════════════════════════
#  SLIDE 9: Frontend UI — Pages & Components
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_section_header(slide, "Frontend — UI Pages & Components", "React-based responsive user interface")

# Auth pages
add_shape(slide, Inches(0.8), Inches(2.3), Inches(3.8), Inches(2), BG_CARD, ACCENT1)
add_text(slide, Inches(1.0), Inches(2.4), Inches(3.4), Inches(0.4),
         "🔑  Authentication Pages", font_size=16, color=ACCENT1, bold=True)
add_multiline(slide, Inches(1.0), Inches(2.9), Inches(3.4), Inches(1.2),
              ["Login.js — Email/password login form",
               "Register.js — Multi-role registration with location"],
              font_size=12, bullet=True, color=LIGHT_GRAY)

# Dashboard routing
add_shape(slide, Inches(5.0), Inches(2.3), Inches(3.5), Inches(2), BG_CARD, ACCENT3)
add_text(slide, Inches(5.2), Inches(2.4), Inches(3.1), Inches(0.4),
         "🔀  Smart Dashboard Router", font_size=16, color=ACCENT3, bold=True)
add_multiline(slide, Inches(5.2), Inches(2.9), Inches(3.1), Inches(1.2),
              ["Dashboard.js — Routes by user role",
               "ProtectedRoute — Guards auth-only pages"],
              font_size=12, bullet=True, color=LIGHT_GRAY)

# Shared components
add_shape(slide, Inches(8.9), Inches(2.3), Inches(3.8), Inches(2), BG_CARD, ACCENT2)
add_text(slide, Inches(9.1), Inches(2.4), Inches(3.4), Inches(0.4),
         "🧩  Shared Components", font_size=16, color=ACCENT2, bold=True)
add_multiline(slide, Inches(9.1), Inches(2.9), Inches(3.4), Inches(1.2),
              ["MapComponent.js — Leaflet map integration",
               "Navbar.js — Role-aware navigation bar"],
              font_size=12, bullet=True, color=LIGHT_GRAY)

# Three role dashboards
roles = [
    ("🍽️ Donor Dashboard", ACCENT1, [
        "Create food donation (form + GPS)",
        "View donation history with OTP",
        "Track donation status in real-time",
        "Receive acceptance notifications"
    ]),
    ("🏢 NGO Dashboard", ACCENT2, [
        "Browse pending donations (live feed)",
        "Accept/Reject with reason",
        "Assign volunteers from roster",
        "View all requests & delivery status"
    ]),
    ("🚴 Volunteer Dashboard", ACCENT3, [
        "View assigned delivery tasks",
        "Update status (picked → in transit → delivered)",
        "Enter OTP for pickup verification",
        "View completed delivery history"
    ]),
]

for i, (title, color, points) in enumerate(roles):
    x = Inches(0.8 + i * 4.1)
    add_shape(slide, x, Inches(4.6), Inches(3.7), Inches(2.7), BG_CARD, color)
    add_text(slide, x + Inches(0.2), Inches(4.7), Inches(3.3), Inches(0.4),
             title, font_size=15, color=color, bold=True)
    add_multiline(slide, x + Inches(0.2), Inches(5.2), Inches(3.3), Inches(2),
                  points, font_size=11, bullet=True, color=LIGHT_GRAY)

add_slide_number(slide, 9)


# ═══════════════════════════════════════════════════════════════════════════════
#  SLIDE 10: Frontend State Management & API Layer
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_section_header(slide, "Frontend — State Management & API Layer",
                   "AuthContext + Axios interceptors for seamless data flow")

# AuthContext card
add_shape(slide, Inches(0.8), Inches(2.4), Inches(5.5), Inches(4.3), BG_CARD, ACCENT1)
add_text(slide, Inches(1.0), Inches(2.5), Inches(5), Inches(0.4),
         "AuthContext (React Context API)", font_size=20, color=ACCENT1, bold=True)
add_multiline(slide, Inches(1.0), Inches(3.1), Inches(5), Inches(3.5),
              ["Global state for user authentication across all components",
               "Stores: user object, JWT token, loading state",
               "Provides login(), register(), logout() functions",
               "On app load → calls GET /api/auth/me to revalidate token",
               "Wraps entire app via <AuthProvider> in index.js",
               "Eliminates prop drilling — any component can access auth state"],
              font_size=13, bullet=True, color=LIGHT_GRAY)

# Axios Interceptors card
add_shape(slide, Inches(6.8), Inches(2.4), Inches(5.7), Inches(4.3), BG_CARD, ACCENT2)
add_text(slide, Inches(7.0), Inches(2.5), Inches(5.3), Inches(0.4),
         "Axios Interceptors (api.js)", font_size=20, color=ACCENT2, bold=True)
add_multiline(slide, Inches(7.0), Inches(3.1), Inches(5.3), Inches(3.5),
              ["Request Interceptor: Auto-attaches JWT to every API call",
               "  → Reads token from localStorage",
               "  → Sets Authorization: Bearer <token> header",
               "",
               "Response Interceptor: Handles auth failures globally",
               "  → On 401 response: clears localStorage",
               "  → Auto-redirects to /login page",
               "  → No manual error handling needed per page"],
              font_size=13, bullet=True, color=LIGHT_GRAY)

add_slide_number(slide, 10)


# ═══════════════════════════════════════════════════════════════════════════════
#  SLIDE 11: Notifications & Real-time Features
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_section_header(slide, "Notifications & Real-Time Features",
                   "Push notifications, email alerts & GPS tracking")

features = [
    ("📲", "Firebase Cloud\nMessaging (FCM)", ACCENT1,
     ["Push notifications via Firebase Admin SDK",
      "Triggered on: donation accepted, volunteer assigned",
      "Uses user's fcmToken stored in User schema",
      "Silent skip if token missing (graceful degradation)"]),
    ("📧", "Email\nNotifications", ACCENT2,
     ["Nodemailer with SMTP (Gmail transport)",
      "All NGOs notified when new food listed",
      "Email includes food type, quantity, location",
      "Configured via .env (SMTP host, credentials)"]),
    ("🗺️", "GPS & Map\nIntegration", ACCENT3,
     ["Leaflet + React-Leaflet for interactive maps",
      "Pickup location coordinates stored in donation",
      "currentLocation tracking on Delivery schema",
      "Visual map markers for donor/pickup locations"]),
]

for i, (icon, title, color, points) in enumerate(features):
    x = Inches(0.6 + i * 4.2)
    add_shape(slide, x, Inches(2.4), Inches(3.8), Inches(4.4), BG_CARD, color)
    add_icon_circle(slide, x + Inches(1.3), Inches(2.6), Inches(1), color, icon, 30)
    add_text(slide, x + Inches(0.2), Inches(3.8), Inches(3.4), Inches(0.7),
             title, font_size=16, color=WHITE, bold=True, alignment=PP_ALIGN.CENTER)
    add_multiline(slide, x + Inches(0.3), Inches(4.6), Inches(3.3), Inches(2.2),
                  points, font_size=12, bullet=True, color=LIGHT_GRAY)

add_slide_number(slide, 11)


# ═══════════════════════════════════════════════════════════════════════════════
#  SLIDE 12: Agile Scrum Methodology
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_section_header(slide, "Development Methodology — Agile Scrum",
                   "3 sprints with rotating roles and daily standups")

sprints = [
    ("Sprint 1", "Foundation", "Mar 1–8", ACCENT1,
     ["Role: Scrum Master",
      "Project setup & GitHub board config",
      "MongoDB Atlas connection established",
      "MVC folder structure created",
      "User schema + Bcrypt hashing",
      "Auth routes (register, login, /me)",
      "Postman API testing & merge conflict resolution",
      "Sprint Retro: CORS & OTP noted as tech debt"]),
    ("Sprint 2", "Core Features", "Mar 14–17", ACCENT2,
     ["Role: Developer",
      "POST /food/create — OTP generation",
      "GET /food/pending — server-side expiry filter",
      "PUT /food/accept — FCM notification to donor",
      "POST /ngo/assign — Delivery schema creation",
      "4-digit volunteer OTP generation",
      "Push notification integration (Firebase)",
      "Email notification system (Nodemailer)"]),
    ("Sprint 3", "Testing & QA", "Mar 18–22", ACCENT3,
     ["Role: Tester",
      "JWT token flow validation",
      "ProtectedRoute auth guard testing",
      "Food creation + OTP pipeline test",
      "NGO Dashboard UX review",
      "window.prompt() UX gap identified",
      "Full regression: Register → Create → Accept → Assign",
      "Final demo sign-off ✓"]),
]

for i, (sprint, theme, dates, color, points) in enumerate(sprints):
    x = Inches(0.5 + i * 4.2)
    add_shape(slide, x, Inches(2.3), Inches(3.8), Inches(4.8), BG_CARD, color)
    add_text(slide, x + Inches(0.2), Inches(2.4), Inches(3.4), Inches(0.4),
             sprint, font_size=22, color=color, bold=True)
    add_text(slide, x + Inches(0.2), Inches(2.85), Inches(3.4), Inches(0.35),
             f"{theme}  •  {dates}", font_size=12, color=MID_GRAY)
    add_multiline(slide, x + Inches(0.2), Inches(3.3), Inches(3.4), Inches(3.5),
                  points, font_size=11, bullet=True, color=LIGHT_GRAY)

add_slide_number(slide, 12)


# ═══════════════════════════════════════════════════════════════════════════════
#  SLIDE 13: Key Features Summary
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)
add_section_header(slide, "Key Features Summary")

features = [
    ("🍽️", "Food Donation\nManagement", "Complete CRUD for\nfood listings", ACCENT1),
    ("👥", "Role-Based\nDashboards", "Donor, NGO,\nVolunteer views", ACCENT2),
    ("🔐", "JWT + Bcrypt\nSecurity", "Token auth with\nhashed passwords", ACCENT3),
    ("📱", "OTP\nVerification", "Secure food\nhandoff at pickup", ACCENT4),
    ("🗺️", "GPS &\nMaps", "Leaflet maps for\nlocation tracking", RGBColor(0x8B, 0x5C, 0xF6)),
    ("🔔", "Push & Email\nNotifications", "FCM push +\nNodemailer email", RGBColor(0xEC, 0x48, 0x99)),
]

for i, (icon, title, desc, color) in enumerate(features):
    col = i % 6
    x = Inches(0.5 + col * 2.1)
    y = Inches(2.5)
    add_shape(slide, x, y, Inches(1.9), Inches(3.5), BG_CARD, color)
    add_icon_circle(slide, x + Inches(0.5), y + Inches(0.3), Inches(0.9), color, icon, 28)
    add_text(slide, x + Inches(0.1), y + Inches(1.4), Inches(1.7), Inches(0.6),
             title, font_size=13, color=WHITE, bold=True, alignment=PP_ALIGN.CENTER)
    add_text(slide, x + Inches(0.1), y + Inches(2.2), Inches(1.7), Inches(0.8),
             desc, font_size=11, color=LIGHT_GRAY, alignment=PP_ALIGN.CENTER)

# Stats row at bottom
add_shape(slide, Inches(0.8), Inches(6.3), Inches(11.7), Inches(0.9), BG_CARD)
stats = [
    ("16", "API Endpoints"),
    ("3", "Database Schemas"),
    ("4", "User Roles"),
    ("3", "Sprint Cycles"),
    ("6", "Dashboard Pages"),
]
for i, (num, label) in enumerate(stats):
    x = Inches(1.0 + i * 2.3)
    add_text(slide, x, Inches(6.35), Inches(1.5), Inches(0.4),
             num, font_size=28, color=ACCENT1, bold=True, alignment=PP_ALIGN.CENTER)
    add_text(slide, x, Inches(6.7), Inches(1.5), Inches(0.3),
             label, font_size=11, color=MID_GRAY, alignment=PP_ALIGN.CENTER)

add_slide_number(slide, 13)


# ═══════════════════════════════════════════════════════════════════════════════
#  SLIDE 14: Thank You
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide)

# Decorative bar
bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, SLIDE_HEIGHT - Inches(0.08), SLIDE_WIDTH, Inches(0.08))
bar.fill.solid()
bar.fill.fore_color.rgb = ACCENT1
bar.line.fill.background()

# Decorative circles
add_icon_circle(slide, Inches(1.5), Inches(0.8), Inches(2), RGBColor(0x1E, 0x3A, 0x5F), "🍽️", 50)
add_icon_circle(slide, Inches(10), Inches(4.5), Inches(2), RGBColor(0x14, 0x4D, 0x3E), "🤝", 50)

add_accent_line(slide, Inches(5.2), Inches(2.4), Inches(3), ACCENT2)
add_text(slide, Inches(2), Inches(2.7), Inches(9.3), Inches(1),
         "Thank You!", font_size=52, color=WHITE, bold=True, alignment=PP_ALIGN.CENTER)
add_text(slide, Inches(2), Inches(3.7), Inches(9.3), Inches(0.6),
         "Questions & Discussion", font_size=24, color=ACCENT2, alignment=PP_ALIGN.CENTER)
add_text(slide, Inches(2), Inches(4.5), Inches(9.3), Inches(0.6),
         "Savour Meals — Reducing Food Waste, One Donation at a Time", font_size=16, color=MID_GRAY,
         alignment=PP_ALIGN.CENTER)

# Tech recap bar
add_shape(slide, Inches(3.5), Inches(5.5), Inches(6.3), Inches(0.8), BG_CARD, ACCENT1)
add_text(slide, Inches(3.7), Inches(5.6), Inches(5.9), Inches(0.6),
         "MongoDB  •  Express.js  •  React  •  Node.js  •  Firebase  •  Leaflet",
         font_size=14, color=LIGHT_GRAY, alignment=PP_ALIGN.CENTER)

add_slide_number(slide, 14)


# ─── Save ────────────────────────────────────────────────────────────────────
output_path = r"c:\Users\ashwa\OneDrive\Desktop\Savour-Meals-main\Savour_Meals_Presentation.pptx"
prs.save(output_path)
print(f"✅ Presentation saved to: {output_path}")
print(f"   Total slides: {len(prs.slides)}")
