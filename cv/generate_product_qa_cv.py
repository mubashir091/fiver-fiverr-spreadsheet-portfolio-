from pathlib import Path
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, KeepTogether

BASE_DIR = Path(__file__).resolve().parent
OUT = str(BASE_DIR / 'Mubashir_Azeem_Product_QA_Intern_CV.pdf')
NAVY=colors.HexColor('#173B5E'); BLUE=colors.HexColor('#2E6F9E'); DARK=colors.HexColor('#263445'); GREY=colors.HexColor('#5D6B78'); LINE=colors.HexColor('#D5DEE7')
styles=getSampleStyleSheet()
styles.add(ParagraphStyle(name='Name',fontName='Helvetica-Bold',fontSize=22,leading=25,textColor=NAVY,spaceAfter=2))
styles.add(ParagraphStyle(name='Role',fontName='Helvetica-Bold',fontSize=10,leading=13,textColor=BLUE,spaceAfter=5))
styles.add(ParagraphStyle(name='Contact',fontName='Helvetica',fontSize=8.4,leading=11,textColor=GREY))
styles.add(ParagraphStyle(name='Section',fontName='Helvetica-Bold',fontSize=10,leading=12,textColor=NAVY,spaceBefore=7,spaceAfter=3))
styles.add(ParagraphStyle(name='BodyX',fontName='Helvetica',fontSize=8.45,leading=11.1,textColor=DARK,spaceAfter=2))
styles.add(ParagraphStyle(name='SmallX',fontName='Helvetica',fontSize=8.0,leading=10.2,textColor=DARK,spaceAfter=1.5))
styles.add(ParagraphStyle(name='BulletX',fontName='Helvetica',fontSize=8.15,leading=10.4,leftIndent=9,firstLineIndent=-6,textColor=DARK,spaceAfter=1.5))
styles.add(ParagraphStyle(name='ProjectTitle',fontName='Helvetica-Bold',fontSize=8.5,leading=10.5,textColor=DARK,spaceAfter=1))
P=lambda s,style='BodyX': Paragraph(s,styles[style])
flow=[P('MUBASHIR AZEEM','Name'),P('PRODUCT QA INTERN CANDIDATE  |  MBBS STUDENT','Role'),P('Pakistan  •  mubashirazeem091@gmail.com','Contact'),Spacer(1,3)]
rule=Table([['']],colWidths=[176*mm],rowHeights=[1.2]); rule.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,-1),BLUE)])); flow += [rule,Spacer(1,3)]
flow += [P('PROFILE','Section'),P('MBBS student with a strong interest in product quality, usability and educational technology. Careful and methodical when checking information, testing spreadsheet workflows and documenting unexpected results. Built and reviewed practical Excel-based portfolio projects with structured validation and automated checks. Keen to apply a detail-focused approach to testing website features and reviewing educational content.')]
flow.append(P('RELEVANT SKILLS','Section'))
for x in ['<b>Functional testing:</b> following steps, checking expected results, trying normal and edge-case inputs, and retesting after changes.','<b>Bug documentation:</b> recording the issue, steps to reproduce, expected result, actual result and supporting evidence.','<b>Content accuracy:</b> careful review of wording, consistency, factual details and presentation; comfortable with science and educational material.','<b>Data and spreadsheet checks:</b> Excel, Google Sheets and WPS Office; validating entries, formulas, dropdowns, flags and output consistency.','<b>Technical tools:</b> basic Python, Pandas, OpenPyXL, ReportLab and GitHub-based project workflows.']:
    flow.append(P('• '+x,'BulletX'))
flow.append(P('PRACTICAL PROJECT EXPERIENCE','Section'))
for title,desc in [('Customer Database Cleaning & Validation','Created a sample workflow to standardize records, detect exact duplicates, flag missing or invalid values and produce validation reports. Reviewed whether uncertain values were flagged rather than silently changed.'),('E-commerce Inventory Management','Built a spreadsheet sample with product records, stock monitoring, reorder suggestions, dashboard indicators and a category chart. Used structured checks to review workbook outputs.'),('Sales Performance Dashboard','Developed sales reporting workbooks with revenue, profit, margin, monthly trends and dashboard views. Project includes test scripts and formula-validation checks.'),('Business Finance Manager V2','Built a multi-sheet finance-management sample with journal checks, receivables/payables, inventory costing, budgets and financial reports. Added validation rules and automated tests for key calculations and input cases.')]:
    flow.append(KeepTogether([P(title,'ProjectTitle'),P(desc,'SmallX')]))
flow += [P('EDUCATION','Section'),P('<b>MBBS — Bachelor of Medicine and Bachelor of Surgery</b><br/>Medical student | Current studies'),P('WORKING APPROACH','Section'),P('I follow test instructions carefully, compare actual behaviour with expected behaviour, keep notes clear and concise, and report problems without guessing at causes. I am willing to learn the team’s testing process and tools.'),Spacer(1,4),P('Portfolio repository: github.com/mubashir091/fiver-fiverr-spreadsheet-portfolio-','Contact')]
def footer(canvas,doc):
    canvas.saveState(); w,h=A4; canvas.setStrokeColor(LINE); canvas.setLineWidth(.5); canvas.line(17*mm,9*mm,w-17*mm,9*mm); canvas.setFont('Helvetica',7); canvas.setFillColor(GREY); canvas.drawRightString(w-17*mm,5.5*mm,'Mubashir Azeem  |  Product QA Intern'); canvas.restoreState()
doc=SimpleDocTemplate(OUT,pagesize=A4,rightMargin=17*mm,leftMargin=17*mm,topMargin=13*mm,bottomMargin=12*mm,title='Mubashir Azeem - Product QA Intern CV',author='Mubashir Azeem')
doc.build(flow,onFirstPage=footer,onLaterPages=footer)
print(OUT)
