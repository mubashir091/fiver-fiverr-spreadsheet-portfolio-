from pathlib import Path
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, KeepTogether

BASE_DIR = Path(__file__).resolve().parent
OUT = BASE_DIR / "Mubashir_Azeem_Video_Editor_CV.pdf"

NAVY = colors.HexColor("#173B5E")
BLUE = colors.HexColor("#2E6F9E")
DARK = colors.HexColor("#263445")
GREY = colors.HexColor("#5D6B78")
LINE = colors.HexColor("#D5DEE7")
PALE = colors.HexColor("#EEF3F7")

styles = getSampleStyleSheet()
styles.add(ParagraphStyle(name="NameCV", fontName="Helvetica-Bold", fontSize=21, leading=24, textColor=NAVY, spaceAfter=2))
styles.add(ParagraphStyle(name="RoleCV", fontName="Helvetica-Bold", fontSize=9.5, leading=12, textColor=BLUE, spaceAfter=4))
styles.add(ParagraphStyle(name="ContactCV", fontName="Helvetica", fontSize=7.8, leading=10, textColor=GREY))
styles.add(ParagraphStyle(name="SectionCV", fontName="Helvetica-Bold", fontSize=9.3, leading=11, textColor=NAVY, spaceBefore=6, spaceAfter=3))
styles.add(ParagraphStyle(name="BodyCV", fontName="Helvetica", fontSize=8.0, leading=10.2, textColor=DARK, spaceAfter=2))
styles.add(ParagraphStyle(name="BulletCV", fontName="Helvetica", fontSize=7.8, leading=9.8, leftIndent=9, firstLineIndent=-6, textColor=DARK, spaceAfter=1.3))
styles.add(ParagraphStyle(name="ProjectCV", fontName="Helvetica-Bold", fontSize=8.1, leading=9.8, textColor=DARK, spaceAfter=1))
styles.add(ParagraphStyle(name="SmallCV", fontName="Helvetica", fontSize=7.5, leading=9.3, textColor=GREY))

P = lambda text, style="BodyCV": Paragraph(text, styles[style])
story = [
    P("MUBASHIR AZEEM", "NameCV"),
    P("VIDEO EDITOR  |  DIGITAL CONTENT CREATOR", "RoleCV"),
    P("Lahore, Pakistan &nbsp; • &nbsp; Email: mubashirazeem091@gmail.com &nbsp; • &nbsp; Phone: [Add phone number]", "ContactCV"),
    P("Portfolio / Showreel: [Add your video portfolio link]", "ContactCV"),
    Spacer(1, 4),
]
rule = Table([[""]], colWidths=[176*mm], rowHeights=[1.1])
rule.setStyle(TableStyle([("BACKGROUND", (0,0), (-1,-1), BLUE)]))
story += [rule, Spacer(1, 2)]

def section(title):
    story.append(P(title.upper(), "SectionCV"))
    line = Table([[""]], colWidths=[176*mm], rowHeights=[0.45])
    line.setStyle(TableStyle([("BACKGROUND", (0,0), (-1,-1), LINE)]))
    story.append(line)
    story.append(Spacer(1, 2))

def bullet(text):
    story.append(P("• " + text, "BulletCV"))

section("Professional Profile")
story.append(P(
    "Creative and detail-oriented digital video content creator with hands-on experience developing "
    "YouTube and social-media video concepts, planning story-led scenes, and shaping content for online "
    "audiences. Comfortable working through the creative process from an initial idea and script to "
    "scene planning, narration, dialogue, visual references, and a coherent sequence. Interested in "
    "producing clear, engaging videos for social platforms, YouTube, and digital marketing, with a focus "
    "on storytelling, pacing, consistency, and meeting project requirements."
))

section("Core Skills")
skills = [
    ("Video content development", "YouTube and social-media formats"),
    ("Storytelling and scene planning", "Short-form content (Reels / Shorts)"),
    ("Video sequencing and pacing", "Transitions and visual presentation"),
    ("Music and sound-effect selection", "Audio and visual consistency"),
    ("Creative scripting and narration", "Attention to detail and deadlines"),
]
rows = [[P("<b>" + a + "</b>", "BodyCV"), P("<b>" + b + "</b>", "BodyCV")] for a,b in skills]
grid = Table(rows, colWidths=[88*mm, 88*mm])
grid.setStyle(TableStyle([
    ("BACKGROUND", (0,0), (-1,-1), PALE),
    ("BOX", (0,0), (-1,-1), 0.45, LINE),
    ("INNERGRID", (0,0), (-1,-1), 0.35, LINE),
    ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
    ("LEFTPADDING", (0,0), (-1,-1), 6),
    ("RIGHTPADDING", (0,0), (-1,-1), 5),
    ("TOPPADDING", (0,0), (-1,-1), 3),
    ("BOTTOMPADDING", (0,0), (-1,-1), 2),
]))
story += [grid]

section("Relevant Video & Content Projects")
story.append(KeepTogether([
    P("Independent Video Content & Storytelling Projects", "ProjectCV"),
    P("Self-directed creative work | [Add dates]", "SmallCV"),
    P("• Developed original video concepts for YouTube and short-form digital platforms, focusing on an engaging opening, a clear story progression, and a satisfying ending.", "BulletCV"),
    P("• Planned scene-by-scene content, including narration, character dialogue, visual direction, and supporting imagery for story-based videos.", "BulletCV"),
    P("• Created and organized visual references to support a consistent look for recurring characters, settings, and scenes.", "BulletCV"),
    P("• Considered pacing, scene transitions, background music, and sound effects as part of the overall viewing experience.", "BulletCV"),
    P("• Reviewed creative output and refined scripts, scene order, and visual presentation to improve clarity and continuity.", "BulletCV"),
]))
story.append(Spacer(1, 2))
story.append(KeepTogether([
    P("AI-Assisted Digital Content Development", "ProjectCV"),
    P("• Explored AI-assisted workflows for developing visual content and video concepts, while keeping the story, creative direction, and final presentation aligned with the intended audience.", "BulletCV"),
    P("• Prepared structured prompts and creative briefs to communicate scene requirements, visual style, and content objectives.", "BulletCV"),
]))

section("Production Knowledge")
bullet("<b>Pre-production:</b> Understanding the brief, researching the topic, developing a concept, preparing scripts, and planning scenes.")
bullet("<b>Editing workflow:</b> Organizing material, arranging scenes in a logical sequence, maintaining pacing, and keeping the story easy to follow.")
bullet("<b>Post-production awareness:</b> Understanding the role of transitions, sound effects, background music, audio balance, and colour consistency in a polished video.")
bullet("<b>Platform awareness:</b> Adapting content structure and presentation for YouTube videos, vertical Shorts, Reels, and digital campaigns.")

section("Software & Tools")
story.append(P(
    "<b>Video editing software:</b> [Add the editor(s) you genuinely use — e.g., CapCut, Premiere Pro, DaVinci Resolve]<br/>"
    "<b>Other tools:</b> AI-assisted creative tools and digital content-planning tools.<br/>"
    "<b>General:</b> Microsoft Office, online collaboration, and digital file organization."
))

section("Education")
story.append(P("<b>MBBS — Bachelor of Medicine and Bachelor of Surgery</b><br/>Medical student | [Medical college / university name]"))

section("Professional Strengths")
bullet("Creative approach to visual communication and storytelling.")
bullet("Able to understand instructions, work toward a brief, and respond constructively to feedback.")
bullet("Organized, detail-conscious, and motivated to learn new editing techniques and production trends.")
bullet("Interested in collaborating with creative and marketing teams to deliver content on schedule.")

def footer(canvas, doc):
    canvas.saveState()
    w, h = A4
    canvas.setStrokeColor(LINE)
    canvas.setLineWidth(0.5)
    canvas.line(17*mm, 9*mm, w-17*mm, 9*mm)
    canvas.setFont("Helvetica", 7)
    canvas.setFillColor(GREY)
    canvas.drawRightString(w-17*mm, 5.5*mm, "Mubashir Azeem  |  Video Editor")
    canvas.restoreState()

doc = SimpleDocTemplate(
    str(OUT), pagesize=A4, rightMargin=17*mm, leftMargin=17*mm,
    topMargin=12*mm, bottomMargin=12*mm,
    title="Mubashir Azeem - Video Editor CV", author="Mubashir Azeem"
)
doc.build(story, onFirstPage=footer, onLaterPages=footer)
print(OUT)
