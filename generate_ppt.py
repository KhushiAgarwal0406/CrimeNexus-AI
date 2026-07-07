import collections
import collections.abc
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

# Initialize presentation
prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

# Color Palette
DARK_BG = RGBColor(15, 23, 42)       # Slate 900
TITLE_BLUE = RGBColor(96, 165, 250)   # Blue 400
TEXT_WHITE = RGBColor(255, 255, 255)  # White
TEXT_GRAY = RGBColor(148, 163, 184)   # Slate 400
ACCENT_BLUE = RGBColor(59, 130, 246)  # Blue 500
ACCENT_RED = RGBColor(239, 68, 68)    # Red 500
ACCENT_ORANGE = RGBColor(245, 158, 11) # Orange 500

def set_slide_background(slide):
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = DARK_BG

def add_slide_header(slide, title_text, category_text="CRIMENEXUS AI"):
    # Header shape
    txBox = slide.shapes.add_textbox(Inches(0.75), Inches(0.4), Inches(11.83), Inches(1.2))
    tf = txBox.text_frame
    tf.word_wrap = True
    tf.margin_top = 0
    tf.margin_left = 0
    
    # Category (small)
    p_cat = tf.paragraphs[0]
    p_cat.text = category_text.upper()
    p_cat.font.name = 'Arial'
    p_cat.font.size = Pt(10)
    p_cat.font.bold = True
    p_cat.font.color.rgb = ACCENT_BLUE
    p_cat.space_after = Pt(2)
    
    # Title (large)
    p_title = tf.add_paragraph()
    p_title.text = title_text
    p_title.font.name = 'Arial'
    p_title.font.size = Pt(32)
    p_title.font.bold = True
    p_title.font.color.rgb = TITLE_BLUE

# ==========================================================
# SLIDE 1: Title Slide (Dark Theme)
# ==========================================================
slide_layout = prs.slide_layouts[6] # Blank
slide1 = prs.slides.add_slide(slide_layout)
set_slide_background(slide1)

# Combined text box for title & subtitle to avoid overlaps
title_box = slide1.shapes.add_textbox(Inches(1.0), Inches(2.2), Inches(11.33), Inches(3.5))
tf1 = title_box.text_frame
tf1.word_wrap = True

# Main Title
p1 = tf1.paragraphs[0]
p1.text = "CrimeNexus AI"
p1.font.name = 'Arial'
p1.font.size = Pt(64)
p1.font.bold = True
p1.font.color.rgb = TITLE_BLUE
p1.space_after = Pt(10)

# Subtitle
p2 = tf1.add_paragraph()
p2.text = "AI-Powered Crime Intelligence & Analytical Platform"
p2.font.name = 'Arial'
p2.font.size = Pt(24)
p2.font.color.rgb = TEXT_WHITE
p2.space_after = Pt(40)

# Metadata
p3 = tf1.add_paragraph()
p3.text = "Karnataka State Police Modernization MVP  |  Hackathon Pitch Deck"
p3.font.name = 'Arial'
p3.font.size = Pt(14)
p3.font.color.rgb = TEXT_GRAY

# ==========================================================
# SLIDE 2: The Problem
# ==========================================================
slide2 = prs.slides.add_slide(slide_layout)
set_slide_background(slide2)
add_slide_header(slide2, "The Problem: Fragmented Policing")

# Left Column (The State)
left_box = slide2.shapes.add_textbox(Inches(0.75), Inches(2.0), Inches(5.5), Inches(4.5))
ltf = left_box.text_frame
ltf.word_wrap = True
ltf.margin_left = 0

lp1 = ltf.paragraphs[0]
lp1.text = "Current Fragmented State"
lp1.font.name = 'Arial'
lp1.font.size = Pt(20)
lp1.font.bold = True
lp1.font.color.rgb = TEXT_WHITE
lp1.space_after = Pt(15)

bullets_left = [
    "Isolated Excel Sheets: Station-wise registers operate in data silos.",
    "Manual Reporting: High friction to compile state-level statistics.",
    "Reaction-Based: Focus is on responding to incidents post-occurrence.",
    "Hidden Offenders: No automated cross-jurisdiction suspect tracking."
]

for b in bullets_left:
    p = ltf.add_paragraph()
    p.text = "• " + b.split(":")[0] + ":"
    p.font.name = 'Arial'
    p.font.size = Pt(15)
    p.font.bold = True
    p.font.color.rgb = TITLE_BLUE
    p.space_before = Pt(8)
    
    p_desc = ltf.add_paragraph()
    p_desc.text = b.split(":")[1]
    p_desc.font.name = 'Arial'
    p_desc.font.size = Pt(14)
    p_desc.font.color.rgb = TEXT_GRAY
    p_desc.space_after = Pt(5)

# Right Column (The Consequences)
right_box = slide2.shapes.add_textbox(Inches(6.8), Inches(2.0), Inches(5.7), Inches(4.5))
rtf = right_box.text_frame
rtf.word_wrap = True
rtf.margin_left = 0

rp1 = rtf.paragraphs[0]
rp1.text = "Systemic Consequences"
rp1.font.name = 'Arial'
rp1.font.size = Pt(20)
rp1.font.bold = True
rp1.font.color.rgb = ACCENT_RED
rp1.space_after = Pt(15)

bullets_right = [
    "Unoptimized Patrols: Police forces are deployed on intuition, not data.",
    "Active Repeat Criminals: Offenders exploit communication gaps between districts.",
    "Reporting Lag: Days wasted assembling basic briefings for leadership.",
    "Lost Insights: Modus operandi patterns go unnoticed and unshared."
]

for b in bullets_right:
    p = rtf.add_paragraph()
    p.text = "• " + b.split(":")[0] + ":"
    p.font.name = 'Arial'
    p.font.size = Pt(15)
    p.font.bold = True
    p.font.color.rgb = TEXT_WHITE
    p.space_before = Pt(8)
    
    p_desc = rtf.add_paragraph()
    p_desc.text = b.split(":")[1]
    p_desc.font.name = 'Arial'
    p_desc.font.size = Pt(14)
    p_desc.font.color.rgb = TEXT_GRAY
    p_desc.space_after = Pt(5)


# ==========================================================
# SLIDE 3: The Solution
# ==========================================================
slide3 = prs.slides.add_slide(slide_layout)
set_slide_background(slide3)
add_slide_header(slide3, "The Solution: CrimeNexus AI Platform")

# We will create three columns representing cards
col_width = Inches(3.6)
col_gap = Inches(0.4)
left_margin = Inches(0.75)

cards_data = [
    {
        "num": "01",
        "title": "Central Analytics Hub",
        "color": TITLE_BLUE,
        "bullets": [
            "Consolidates fragmented station records into an active search database.",
            "Dynamic dashboards detailing crime distribution, counts, and temporal lines."
        ]
    },
    {
        "num": "02",
        "title": "Predictive Risk engine",
        "color": ACCENT_ORANGE,
        "bullets": [
            "Incorporate trained ML models to assign threat indices instantly.",
            "Visual probability curves highlight primary drivers of incident severity."
        ]
    },
    {
        "num": "03",
        "title": "Linked Network Maps",
        "color": ACCENT_BLUE,
        "bullets": [
            "NetworkX relationship models mapping suspects, cases, and victims.",
            "Instantly isolates repeat offenders and coordinate crime syndicates."
        ]
    }
]

for idx, card in enumerate(cards_data):
    col_left = left_margin + idx * (col_width + col_gap)
    card_box = slide3.shapes.add_textbox(col_left, Inches(2.2), col_width, Inches(4.5))
    ctf = card_box.text_frame
    ctf.word_wrap = True
    ctf.margin_left = 0
    
    # Card Number
    cp1 = ctf.paragraphs[0]
    cp1.text = card["num"]
    cp1.font.name = 'Arial'
    cp1.font.size = Pt(36)
    cp1.font.bold = True
    cp1.font.color.rgb = card["color"]
    cp1.space_after = Pt(5)
    
    # Title
    cp2 = ctf.add_paragraph()
    cp2.text = card["title"]
    cp2.font.name = 'Arial'
    cp2.font.size = Pt(20)
    cp2.font.bold = True
    cp2.font.color.rgb = TEXT_WHITE
    cp2.space_after = Pt(15)
    
    # Bullets
    for b in card["bullets"]:
        p = ctf.add_paragraph()
        p.text = "✔  " + b
        p.font.name = 'Arial'
        p.font.size = Pt(14)
        p.font.color.rgb = TEXT_GRAY
        p.space_after = Pt(10)


# ==========================================================
# SLIDE 4: Technical Architecture
# ==========================================================
slide4 = prs.slides.add_slide(slide_layout)
set_slide_background(slide4)
add_slide_header(slide4, "Architecture & Tech Stack")

# Left Column (Technology stack list)
tech_box = slide4.shapes.add_textbox(Inches(0.75), Inches(2.0), Inches(5.5), Inches(4.5))
ttf = tech_box.text_frame
ttf.word_wrap = True
ttf.margin_left = 0

tp1 = ttf.paragraphs[0]
tp1.text = "Engineered stack"
tp1.font.name = 'Arial'
tp1.font.size = Pt(20)
tp1.font.bold = True
tp1.font.color.rgb = TEXT_WHITE
tp1.space_after = Pt(15)

techs = [
    ("Streamlit UI", "Enables reactive dashboard views, real-time filters, and layout rendering."),
    ("Scikit-Learn ML", "Powers Random Forest risk assessment and pipeline preprocessing."),
    ("NetworkX Engine", "Executes graph algorithms to identify offender-victim-case networks."),
    ("Pydeck Maps", "Visualizes geographical incident clusters on dark map tiles."),
    ("Plotly Charts", "Generates interactive time, severity, and categorical metrics.")
]

for name, desc in techs:
    p = ttf.add_paragraph()
    p.text = "▪ " + name
    p.font.name = 'Arial'
    p.font.size = Pt(16)
    p.font.bold = True
    p.font.color.rgb = TITLE_BLUE
    p.space_before = Pt(5)
    
    p_desc = ttf.add_paragraph()
    p_desc.text = desc
    p_desc.font.name = 'Arial'
    p_desc.font.size = Pt(13)
    p_desc.font.color.rgb = TEXT_GRAY
    p_desc.space_after = Pt(4)

# Right Column (Workflow diagram/steps)
work_box = slide4.shapes.add_textbox(Inches(6.8), Inches(2.0), Inches(5.7), Inches(4.5))
wtf = work_box.text_frame
wtf.word_wrap = True
wtf.margin_left = 0

wp1 = wtf.paragraphs[0]
wp1.text = "Dynamic Data Pipeline"
wp1.font.name = 'Arial'
wp1.font.size = Pt(20)
wp1.font.bold = True
wp1.font.color.rgb = ACCENT_BLUE
wp1.space_after = Pt(15)

steps = [
    ("1. Data Ingestion", "Raw CSV dataset loaded and engineered with date-time hour categories."),
    ("2. ML Risk Pipeline", "Preprocessor OneHotEncodes categories, StandardScales numericals, and runs Random Forest classifier."),
    ("3. Network Analysis", "Constructs relational networks, scaling nodes by incident connection frequencies."),
    ("4. Anomaly Alerts", "Applies comparison algorithms to detect localized surges vs monthly averages."),
    ("5. Intelligence Reports", "Assembles parameters to output structured operational briefs.")
]

for name, desc in steps:
    p = wtf.add_paragraph()
    p.text = name
    p.font.name = 'Arial'
    p.font.size = Pt(15)
    p.font.bold = True
    p.font.color.rgb = TEXT_WHITE
    p.space_before = Pt(5)
    
    p_desc = wtf.add_paragraph()
    p_desc.text = desc
    p_desc.font.name = 'Arial'
    p_desc.font.size = Pt(13)
    p_desc.font.color.rgb = TEXT_GRAY
    p_desc.space_after = Pt(4)


# ==========================================================
# SLIDE 5: Risk Prediction (ML Rigor)
# ==========================================================
slide5 = prs.slides.add_slide(slide_layout)
set_slide_background(slide5)
add_slide_header(slide5, "Predictive Risk ML Engine")

# Left: Performance Metrics
perf_box = slide5.shapes.add_textbox(Inches(0.75), Inches(2.0), Inches(5.5), Inches(4.5))
ptf = perf_box.text_frame
ptf.word_wrap = True
ptf.margin_left = 0

pp1 = ptf.paragraphs[0]
pp1.text = "Model Metrics & Training"
pp1.font.name = 'Arial'
pp1.font.size = Pt(20)
pp1.font.bold = True
pp1.font.color.rgb = TEXT_WHITE
pp1.space_after = Pt(15)

bullets_perf = [
    "Classification Target: Predict case risk level (Low, Medium, High).",
    "Balanced Dataset: Rejection sampling yields 250 records per class.",
    "Accuracy Score: 84.67% test accuracy achieved.",
    "Stratified Evaluation: Stable F1-scores across Low (0.89), Medium (0.76), and High (0.88).",
    "Class Balancing: Trained with class_weight='balanced' parameter."
]

for b in bullets_perf:
    p = ptf.add_paragraph()
    p.text = "• " + b.split(":")[0] + ":"
    p.font.name = 'Arial'
    p.font.size = Pt(15)
    p.font.bold = True
    p.font.color.rgb = TITLE_BLUE
    p.space_before = Pt(6)
    
    p_desc = ptf.add_paragraph()
    p_desc.text = b.split(":")[1]
    p_desc.font.name = 'Arial'
    p_desc.font.size = Pt(13)
    p_desc.font.color.rgb = TEXT_GRAY
    p_desc.space_after = Pt(4)

# Right: Verification test cases
cases_box = slide5.shapes.add_textbox(Inches(6.8), Inches(2.0), Inches(5.7), Inches(4.5))
ctf = cases_box.text_frame
ctf.word_wrap = True
ctf.margin_left = 0

cp1 = ctf.paragraphs[0]
cp1.text = "Verified Target Test Profiles"
cp1.font.name = 'Arial'
cp1.font.size = Pt(20)
cp1.font.bold = True
cp1.font.color.rgb = ACCENT_ORANGE
cp1.space_after = Pt(15)

cases_data = [
    ("Low Risk Profile", "Theft in Tumakuru, Low Severity, 0 prior offenses. Hour: 11:00.\nResult: LOW RISK (92.0% Confidence)"),
    ("Medium Risk Profile", "Assault in Ballari, Medium Severity, 3 prior offenses. Hour: 20:00.\nResult: MEDIUM RISK (67.6% Confidence)"),
    ("High Risk Profile", "Homicide in Bengaluru, Critical Severity, 15 prior offenses. Hour: 23:00.\nResult: HIGH RISK (99.3% Confidence)")
]

for title, desc in cases_data:
    p = ctf.add_paragraph()
    p.text = "✔ " + title
    p.font.name = 'Arial'
    p.font.size = Pt(15)
    p.font.bold = True
    p.font.color.rgb = TEXT_WHITE
    p.space_before = Pt(8)
    
    p_desc = ctf.add_paragraph()
    p_desc.text = desc
    p_desc.font.name = 'Arial'
    p_desc.font.size = Pt(13)
    p_desc.font.color.rgb = TEXT_GRAY
    p_desc.space_after = Pt(4)


# ==========================================================
# SLIDE 6: Criminal Network Analysis
# ==========================================================
slide6 = prs.slides.add_slide(slide_layout)
set_slide_background(slide6)
add_slide_header(slide6, "Criminal Network Analysis (Link Map)")

# Left column: Features of Network
net_box = slide6.shapes.add_textbox(Inches(0.75), Inches(2.0), Inches(5.5), Inches(4.5))
ntf = net_box.text_frame
ntf.word_wrap = True
ntf.margin_left = 0

np1 = ntf.paragraphs[0]
np1.text = "Visual Link Analysis"
np1.font.name = 'Arial'
np1.font.size = Pt(20)
np1.font.bold = True
np1.font.color.rgb = TEXT_WHITE
np1.space_after = Pt(15)

bullets_net = [
    "Offender Networks: Maps coordinates connecting suspects, cases, victims, and locations.",
    "Node Sizing: Suspect nodes scale automatically based on historical offense counts.",
    "Link Types: Defines explicit ties ('committed', 'targeted', 'occurred_at').",
    "Focus Search: Drill down into individual repeat suspects or case sub-networks."
]

for b in bullets_net:
    p = ntf.add_paragraph()
    p.text = "• " + b.split(":")[0] + ":"
    p.font.name = 'Arial'
    p.font.size = Pt(15)
    p.font.bold = True
    p.font.color.rgb = TITLE_BLUE
    p.space_before = Pt(8)
    
    p_desc = ntf.add_paragraph()
    p_desc.text = b.split(":")[1]
    p_desc.font.name = 'Arial'
    p_desc.font.size = Pt(14)
    p_desc.font.color.rgb = TEXT_GRAY
    p_desc.space_after = Pt(5)

# Right column: Operational Utility
util_box = slide6.shapes.add_textbox(Inches(6.8), Inches(2.0), Inches(5.7), Inches(4.5))
utf = util_box.text_frame
utf.word_wrap = True
utf.margin_left = 0

up1 = utf.paragraphs[0]
up1.text = "Operational Capabilities"
up1.font.name = 'Arial'
up1.font.size = Pt(20)
up1.font.bold = True
up1.font.color.rgb = ACCENT_BLUE
up1.space_after = Pt(15)

bullets_util = [
    "Repeat Offender Tracking: Exposes key individuals contributing disproportionately to crime rates.",
    "Crime Ring Identification: Exposes shared suspects across separate cases.",
    "Targeted Interventions: Informs police divisions on specific high-value suspects.",
    "Visual Evidence: Graphs provide clear, intuitive aids for prosecution briefs."
]

for b in bullets_util:
    p = utf.add_paragraph()
    p.text = "▪ " + b.split(":")[0] + ":"
    p.font.name = 'Arial'
    p.font.size = Pt(15)
    p.font.bold = True
    p.font.color.rgb = TEXT_WHITE
    p.space_before = Pt(8)
    
    p_desc = utf.add_paragraph()
    p_desc.text = b.split(":")[1]
    p_desc.font.name = 'Arial'
    p_desc.font.size = Pt(14)
    p_desc.font.color.rgb = TEXT_GRAY
    p_desc.space_after = Pt(5)


# ==========================================================
# SLIDE 7: Roadmap and Operational Impact
# ==========================================================
slide7 = prs.slides.add_slide(slide_layout)
set_slide_background(slide7)
add_slide_header(slide7, "Operational Impact & Future Roadmap")

# Left Column (Operational Impact)
imp_box = slide7.shapes.add_textbox(Inches(0.75), Inches(2.0), Inches(5.5), Inches(4.5))
itf = imp_box.text_frame
itf.word_wrap = True
itf.margin_left = 0

ip1 = itf.paragraphs[0]
ip1.text = "Policing Impact"
ip1.font.name = 'Arial'
ip1.font.size = Pt(20)
ip1.font.bold = True
ip1.font.color.rgb = TEXT_WHITE
ip1.space_after = Pt(15)

bullets_imp = [
    "Patrol Optimization: Deploy vehicles to high-density hotspot locations.",
    "Time Savings: Automated intelligence summaries save hours of prep work.",
    "Proactive Prevention: Triage cases using machine learning threat risk scoring.",
    "Silo Deconstruction: Centralized data view links regional station records."
]

for b in bullets_imp:
    p = itf.add_paragraph()
    p.text = "✔ " + b.split(":")[0] + ":"
    p.font.name = 'Arial'
    p.font.size = Pt(15)
    p.font.bold = True
    p.font.color.rgb = TITLE_BLUE
    p.space_before = Pt(8)
    
    p_desc = itf.add_paragraph()
    p_desc.text = b.split(":")[1]
    p_desc.font.name = 'Arial'
    p_desc.font.size = Pt(14)
    p_desc.font.color.rgb = TEXT_GRAY
    p_desc.space_after = Pt(5)

# Right Column (Future Roadmap)
road_box = slide7.shapes.add_textbox(Inches(6.8), Inches(2.0), Inches(5.7), Inches(4.5))
rtf7 = road_box.text_frame
rtf7.word_wrap = True
rtf7.margin_left = 0

rp7 = rtf7.paragraphs[0]
rp7.text = "Roadmap & Scaling"
rp7.font.name = 'Arial'
rp7.font.size = Pt(20)
rp7.font.bold = True
rp7.font.color.rgb = ACCENT_BLUE
rp7.space_after = Pt(15)

bullets_road = [
    "Live API Integration: Connect to live CCTNS police records feed.",
    "Local NLP (LLMs): Ingest unstructured FIR text documents to parse MOs.",
    "GPS Patrol Routing: In-vehicle navigation routing to hotspots.",
    "Public Portal: Safe-neighborhood alerts and cyber-fraud reporting."
]

for b in bullets_road:
    p = rtf7.add_paragraph()
    p.text = "▪ " + b.split(":")[0] + ":"
    p.font.name = 'Arial'
    p.font.size = Pt(15)
    p.font.bold = True
    p.font.color.rgb = TEXT_WHITE
    p.space_before = Pt(8)
    
    p_desc = rtf7.add_paragraph()
    p_desc.text = b.split(":")[1]
    p_desc.font.name = 'Arial'
    p_desc.font.size = Pt(14)
    p_desc.font.color.rgb = TEXT_GRAY
    p_desc.space_after = Pt(5)

# Save presentation
prs.save("CrimeNexus_AI_Pitch.pptx")
print("PowerPoint presentation successfully saved as 'CrimeNexus_AI_Pitch.pptx'!")
