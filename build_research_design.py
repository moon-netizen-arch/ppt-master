from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.oxml.xmlchemy import OxmlElement
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.enum.dml import MSO_THEME_COLOR
from pathlib import Path

OUT = Path('Research_Design_Civil_Society_India_Bangladesh.pptx')

# Editorial academic palette: high contrast on an off-white canvas.
NAVY = '14263D'
INK = '1D2A39'
MUTED = '5F6C78'
PAPER = 'F6F7F8'
WHITE = 'FFFFFF'
LINE = 'DCE2E7'
INDIA = 'A64B10'       # deep saffron; contrast >4.5:1 on white
BANGLA = '16734E'      # deep green, accessible on white
BLUE = '356B8C'
PALE_ORANGE = 'F8EDE4'
PALE_GREEN = 'E8F2ED'
PALE_BLUE = 'EAF0F5'
PALE_YELLOW = 'F5E9C9'

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
blank = prs.slide_layouts[6]

# Add two non-placeholder branded shapes directly to the master OOXML; these inherit on every slide.
master = prs.slide_master

def master_rect(shape_id, name, x, y, w, h, fill, descr):
    X,Y,CX,CY=[int(Inches(v)) for v in (x,y,w,h)]
    xml=f'''<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
    <p:nvSpPr><p:cNvPr id="{shape_id}" name="{name}" descr="{descr}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
    <p:spPr><a:xfrm><a:off x="{X}" y="{Y}"/><a:ext cx="{CX}" cy="{CY}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="{fill}"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr></p:sp>'''
    master.shapes._spTree.append(parse_xml(xml))
master_rect(100,'Master left spine',0,0,.08,7.5,NAVY,'Persistent navy brand spine; part of the editable slide master.')
master_rect(101,'Master top hairline',.55,.42,12.25,.018,LINE,'Persistent top grid line; part of the editable slide master.')

# Helpers
def rgb(hexstr): return RGBColor.from_string(hexstr)
def textbox(slide, x,y,w,h,text,size=20,color=INK,bold=False,font='Aptos',align=PP_ALIGN.LEFT,
            valign=MSO_ANCHOR.TOP, margin=0.02, italic=False, tracking=None):
    sh=slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf=sh.text_frame; tf.clear(); tf.word_wrap=True
    tf.margin_left=Inches(margin); tf.margin_right=Inches(margin); tf.margin_top=Inches(margin); tf.margin_bottom=Inches(margin)
    tf.vertical_anchor=valign
    # multiline content gets individually rendered paragraphs
    for i,line in enumerate(str(text).split('\n')):
        p=tf.paragraphs[0] if i==0 else tf.add_paragraph()
        p.alignment=align; p.space_after=Pt(0); p.space_before=Pt(0)
        r=p.add_run(); r.text=line
        r.font.name=font; r.font.size=Pt(size); r.font.bold=bold; r.font.italic=italic; r.font.color.rgb=rgb(color)
    return sh

def rect(slide,x,y,w,h,fill=WHITE,line=LINE,radius=False,trans=0):
    shape=slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    shape.fill.solid(); shape.fill.fore_color.rgb=rgb(fill)
    if trans: shape.fill.transparency=trans
    if line:
        shape.line.color.rgb=rgb(line); shape.line.width=Pt(0.7)
    else: shape.line.fill.background()
    if radius:
        try: shape.adjustments[0]=0.08
        except: pass
    return shape

def circle(slide,x,y,d,fill,line=None):
    sh=slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(d), Inches(d))
    sh.fill.solid(); sh.fill.fore_color.rgb=rgb(fill)
    if line: sh.line.color.rgb=rgb(line)
    else: sh.line.fill.background()
    return sh

def line(slide,x1,y1,x2,y2,color=LINE,width=1.4,dash=None):
    sh=slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    sh.line.color.rgb=rgb(color); sh.line.width=Pt(width)
    if dash:
        try: sh.line.dash_style=dash
        except: pass
    return sh

def add_note(slide, note):
    ns=slide.notes_slide
    ns.notes_text_frame.text=note

def add_desc(shape, desc):
    # Accessibility description on the shape's non-visual properties.
    try:
        nv=shape._element.xpath('.//p:cNvPr')[0]
        nv.set('descr', desc)
    except Exception: pass

def style_transition(slide):
    # PowerPoint Fade, encoded as a standard p:transition node. Safe fallback, not Morph.
    sld=slide._element
    trans=OxmlElement('p:transition'); trans.set('spd','med'); trans.set('advClick','1')
    fade=OxmlElement('p:fade'); trans.append(fade)
    # place transition after clrMapOvr / cSld and before timing/extLst per OOXML order
    timing=sld.find(qn('p:timing'))
    if timing is not None: sld.insert(sld.index(timing),trans)
    else: sld.append(trans)

def base(section, title, n, kicker=None):
    s=prs.slides.add_slide(blank)
    s.background.fill.solid(); s.background.fill.fore_color.rgb=rgb(PAPER)
    # section label + progress bar (editable native objects)
    textbox(s,.62,.50,3.0,.25,section.upper(),11,NAVY,True,margin=0)
    # small progress bar segmented by 5 sections
    sections=['PROBLEM','LITERATURE','FRAMEWORK','METHOD','PLAN']
    active=sections.index(section.upper()) if section.upper() in sections else 0
    for i,sec in enumerate(sections):
        x=8.27+i*.87
        rect(s,x,.50,.70,.055,NAVY if i==active else 'D5DCE2',None)
    textbox(s,.62,.84,12.05,.68,title,36,NAVY,True,'Aptos Display',margin=0)
    if kicker:
        textbox(s,.65,1.58,12,.22,kicker,12.5,MUTED,False,margin=0)
    # footer number + wordmark
    line(s,.62,7.08,12.72,7.08,LINE,.7)
    textbox(s,.65,7.15,4,.18,'ROADS TO DEMOCRACIES  /  UNIVERSITY OF SIEGEN',8.5,MUTED,True,margin=0)
    textbox(s,12.1,7.14,.55,.18,f'{n:02d}',9,MUTED,True,align=PP_ALIGN.RIGHT,margin=0)
    style_transition(s)
    return s

def label(s,x,y,w,text,color=NAVY,bg=PALE_BLUE):
    rect(s,x,y,w,.34,bg,None,True)
    textbox(s,x+.10,y+.045,w-.2,.22,text,10,color,True,margin=0)

def bullet(s,x,y,w,h,text,accent=BLUE,size=18):
    circle(s,x,y+.08,.11,accent)
    textbox(s,x+.24,y,w-.24,h,text,size,INK,False,margin=0)

def card(s,x,y,w,h,title,body,accent=BLUE,bg=WHITE,ts=17,bs=15):
    rect(s,x,y,w,h,bg,LINE,True)
    rect(s,x,y,.07,h,accent,None)
    textbox(s,x+.20,y+.17,w-.38,.35,title,ts,NAVY,True,margin=0)
    textbox(s,x+.20,y+.60,w-.38,h-.73,body,bs,INK,False,margin=0)

def add_text_bullet(s,x,y,body,color=INK,size=17,w=5.5,h=.52,accent=BLUE):
    bullet(s,x,y,w,h,body,accent,size)

# 1 title
s=prs.slides.add_slide(blank)
s.background.fill.solid(); s.background.fill.fore_color.rgb=rgb(PAPER)
# override cover layout-like accents
rect(s,.62,.62,.12,5.95,INDIA,None); rect(s,.78,.62,.12,5.95,BANGLA,None)
label(s,1.25,.78,2.58,'RESEARCH DESIGN',NAVY,PALE_BLUE)
textbox(s,1.25,1.55,10.95,1.72,'Civil Society and\nDemocratic Change in South Asia',36,NAVY,True,'Aptos Display',margin=0)
textbox(s,1.29,3.52,10.6,.80,'A comparative research design on India and Bangladesh',22,MUTED,False,margin=0)
line(s,1.3,4.65,11.9,4.65,LINE,1)
textbox(s,1.3,4.95,6.8,.40,'Md Mehedi Hasan Moon',20,INK,True,margin=0)
textbox(s,1.3,5.43,8.8,.56,'M.A. student · Roads to Democracies\nUniversity of Siegen, Germany',15,MUTED,False,margin=0)
textbox(s,1.3,6.45,5.8,.25,'16 December 2026  ·  Proposal, not findings',11,MUTED,True,margin=0)
# case tags
label(s,9.35,5.15,1.08,'INDIA',INDIA,'F8EDE4'); label(s,10.58,5.15,1.72,'BANGLADESH',BANGLA,'E8F2ED')
# cover footer progress bar
for i in range(5): rect(s,8.29+i*.87,.50,.70,.055,NAVY if i==0 else 'D5DCE2',None)
add_desc(s.shapes[1], 'Two vertical case-color bars: India saffron and Bangladesh green.')
style_transition(s)
add_note(s,"I will present a research design, not completed findings. I want to understand when civil society can strengthen accountability and participation, and when its influence is constrained. I compare India and Bangladesh because they share regional histories and use formal rules to regulate foreign funding, but their recent political trajectories differ. I will treat civil society broadly: movements, NGOs, unions, media, professional groups and rights organisations. My focus is on mechanisms and conditions, rather than assuming that more civic activity automatically produces more democracy. The plan is to use public documents, selected episodes and a small number of expert interviews. The design is exploratory and will be refined after feedback. Source: presenter and programme details supplied in the project brief.")

# 2 opening example
s=base('Problem','Mobilisation opens a political moment, not an outcome',2,'A verified episode frames the puzzle; it is not used as proof of a general effect.')
# horizontal sequence
xs=[.95,3.9,6.85,9.8]
steps=[('JUL–AUG 2024','Student-led protests','Quota dispute widened into broader anti-government mobilisation.',BANGLA,PALE_GREEN),('AUG 2024','Government change','Sheikh Hasina left office; an interim administration followed.',BLUE,PALE_BLUE),('FEB 2025','UN fact-finding','OHCHR documented serious violations during the protest period.',INDIA,PALE_ORANGE),('FEB 2026','National election','A parliamentary vote was held; party participation was uneven.',BANGLA,PALE_GREEN)]
for i,(date,t,b,c,bg) in enumerate(steps):
    dot=circle(s,xs[i]+.08,2.12,.48,c); add_desc(dot,f'Timeline point {i+1}: {date}, {t}.')
    textbox(s,xs[i]+.08,2.18,.48,.25,str(i+1),13,WHITE,True,align=PP_ALIGN.CENTER,margin=0)
    if i<3:
        connector=line(s,xs[i]+.58,2.36,xs[i+1],2.36,LINE,2); add_desc(connector,'Connector between chronological timeline points.')
    panel=rect(s,xs[i],2.85,2.52,2.0,bg,None,True); add_desc(panel,f'{date}: {t}. {b}')
    textbox(s,xs[i]+.16,3.05,2.2,.26,date,11,c,True,margin=0)
    textbox(s,xs[i]+.16,3.43,2.2,.53,t,17,NAVY,True,margin=0)
    textbox(s,xs[i]+.16,4.02,2.18,.70,b,13,INK,False,margin=0)
textbox(s,.95,5.38,11.2,.55,'Design implication: trace both civic agency and the institutional response.',21,NAVY,True,margin=0)
textbox(s,.95,6.14,11.2,.28,'Evidence window: OHCHR (12 Feb 2025); Reuters (13 Feb 2026); IPU Parline (2026).',11,MUTED,False,margin=0)
add_note(s,"I will begin with Bangladesh’s July and August 2024 protests. The UN Human Rights Office investigated violations during this period and published its fact-finding report in February 2025. This is important background, but I will not infer that civil society alone caused the government change. Several actors and institutional conditions mattered. Bangladesh held a parliamentary election on 12 February 2026, after the interim period. The election also raises questions about participation and inclusion, because the Awami League was not on the ballot. Reuters reported the election result and the party’s exclusion; IPU Parline records the election date and parliamentary composition. I will use this sequence to motivate process tracing: how mobilisation, legal change and state response interact over time. Sources: OHCHR, 12 February 2025; Reuters, 13 February 2026; IPU Parline, 2026.")

# 3 problem
s=base('Problem','Civic strength is not democratic influence',3,'The explanatory task is to identify channels, constraints and consequences.')
card(s,.82,2.05,3.66,2.55,'COMMON ASSUMPTION','More associations and activism should produce more voice, scrutiny and accountability.',BLUE,WHITE,17,16)
card(s,4.83,2.05,3.66,2.55,'EMPIRICAL COMPLICATION','Civil actors can be service providers, watchdogs, brokers, movement networks — or politically aligned.',INDIA,WHITE,17,16)
card(s,8.84,2.05,3.66,2.55,'RESEARCH PUZZLE','Why do some civic strategies gain influence while others are channelled, co-opted or constrained?',BANGLA,WHITE,17,16)
rect(s,.82,5.08,11.68,.85,NAVY,None,True)
textbox(s,1.10,5.31,11.1,.36,'Focus: the conditions linking civic action to accountability, participation and rights protection.',18,WHITE,True,align=PP_ALIGN.CENTER,margin=0)
add_note(s,"I will sharpen the problem around a conditional relationship. Classic theories explain how associations may cultivate participation and check power. However, scholarship also shows that organisational form, internal accountability, political alliances and donor incentives can make civic organisations less representative or less autonomous. This means I should not treat civil society as one unified actor or democracy as a single outcome. The research problem is to explain how particular civic actors use specific channels, and how their strategies interact with state regulation, funding and regime context. I will compare mechanisms across cases rather than count organisations or assume a direct causal effect. The outcome concepts will be accountability, meaningful participation and the protection of civic rights. Sources: Diamond (1994); Warren (2001); White (1999); Rahman (2006); Lorch and Mauk (2025).")

# 4 context
s=base('Problem','Shared civic-space rating, different trajectories',4,'Ratings are CIVICUS Monitor classifications, not a full regime score or an independent causal test.')
# dual comparison cards
rect(s,.78,1.93,5.78,4.36,WHITE,LINE,True); rect(s,6.78,1.93,5.78,4.36,WHITE,LINE,True)
rect(s,.78,1.93,5.78,.11,INDIA,None); rect(s,6.78,1.93,5.78,.11,BANGLA,None)
textbox(s,1.08,2.20,2.5,.45,'INDIA',22,INDIA,True,margin=0)
label(s,4.28,2.20,1.85,'CIVICUS 2026',NAVY,PALE_BLUE)
textbox(s,1.08,2.86,5.02,.53,'Repressed civic space',18,NAVY,True,margin=0)
textbox(s,1.08,3.47,5.02,.56,'FCRA 2010; major amendments in 2020; rules updated in 2026.',15,INK,False,margin=0)
textbox(s,1.08,4.26,5.02,.68,'Long-standing electoral institutions coexist with sustained scrutiny of civic freedoms.',15,INK,False,margin=0)
textbox(s,1.08,5.29,5.02,.55,'Regulation: foreign funding, registration, compliance.',13,MUTED,True,margin=0)
textbox(s,7.08,2.20,3.5,.45,'BANGLADESH',22,BANGLA,True,margin=0)
label(s,10.24,2.20,1.85,'CIVICUS 2026',NAVY,PALE_BLUE)
textbox(s,7.08,2.86,5.02,.53,'Repressed civic space',18,NAVY,True,margin=0)
textbox(s,7.08,3.47,5.02,.56,'Post-2024 uprising; 12 Feb 2026 election; Awami League did not contest.',15,INK,False,margin=0)
textbox(s,7.08,4.26,5.02,.68,'Foreign Donations Act 2016 and NGO Affairs Bureau govern foreign-funded activity.',15,INK,False,margin=0)
textbox(s,7.08,5.29,5.02,.55,'Regulation: project approval, reporting, registration.',13,MUTED,True,margin=0)
textbox(s,.9,6.48,11.6,.24,'Both ratings are the watchdog’s assessment; the cases differ in regime trajectory and moment of transition.',11,MUTED,False,margin=0)
add_desc(s.shapes[1], 'Side-by-side country comparison. India is marked saffron; Bangladesh is marked green.')
add_note(s,"I will use the latest CIVICUS Monitor global assessment, its 2026 edition. It classifies both India and Bangladesh as having repressed civic space. This is a civic-freedom assessment, not a complete regime typology, so I will attribute it to CIVICUS. The cases differ in political trajectory: India has long-standing electoral institutions under pressure; Bangladesh experienced the 2024 uprising, interim rule and a February 2026 election. Reuters and IPU report that the Awami League did not contest. Both countries regulate foreign-funded organisations through different legal systems. India’s government describes FCRA as regulating foreign contributions and protecting national interests; ICJ and civil-society critics question its breadth and rights effects. Bangladesh’s NGO Affairs Bureau describes its role as ensuring accountability; Human Rights Watch raises concerns about discretionary oversight and expression. I will analyse these stated rationales and criticisms without treating either as settled. Sources: CIVICUS Monitor (2026); PRS Legislative Research (2026); IPU Parline (2026); Reuters (13 Feb 2026); PIB FCRA factsheet; ICJ (2020); NGOAB/JICA guide; HRW (2016).")

# 5 literature part I
s=base('Literature','Literature 1 / 2 — five strands, no single effect',5,'The literature suggests competing expectations about what associations do.')
items=[('Democratic theory','Diamond (1994); Warren (2001); Edwards (2004)','Associations can enable voice, representation, deliberation and checks — but effects vary by organisational type.'),('Contentious politics','Tarrow (2011); McAdam, Tarrow & Tilly (2001)','Mobilisation depends on opportunities, networks, claims-making and state response.'),('NGOs and state relations','White (1999); Lewis (2004, 2011)','NGO–state boundaries are blurred; “representation of the poor” needs empirical scrutiny.'),('Donors and autonomy','Stiles (2002); Rahman (2006); Lewis (2017)','Funding priorities may professionalise, depoliticise, fragment or redirect advocacy.'),('Civil society and backsliding','Lorch & Mauk (2025)','Comparative work questions whether CSOs reliably stabilise democracy during recession.')]
for i,(a,b,c) in enumerate(items):
    y=1.92+i*.89
    rect(s,.82,y,11.70,.73,WHITE,LINE,True)
    textbox(s,1.02,y+.16,2.05,.33,a,14,NAVY,True,margin=0)
    textbox(s,3.05,y+.15,3.32,.34,b,12,BLUE,True,margin=0)
    textbox(s,6.56,y+.13,5.64,.42,c,13,INK,False,margin=0)
textbox(s,.93,6.48,11.4,.24,'Working synthesis: organisations, resource bases and strategies matter as much as “civic density.”',11,MUTED,True,margin=0)
add_note(s,"I will organise the literature into five connected strands. Democratic theory identifies several potential contributions of associations, including voice, public deliberation and accountability. But Warren emphasises that different kinds of associations produce different democratic effects. The contentious-politics literature helps me examine mobilisation, political opportunities and state responses as interactive processes. Bangladesh studies by White and Lewis question simple distinctions between NGOs and the state, and ask who NGOs represent. Work by Stiles, Rahman and Lewis highlights donor incentives and organisational autonomy. Finally, recent comparative research by Lorch and Mauk questions whether civil society groups consistently protect democracy during democratic recession. Together, these strands support a conditional, actor-centred framework. Academic references are listed in the companion APA file and on the final slide. Sources: Diamond (1994); Warren (2001); Edwards (2004); Tarrow (2011); McAdam et al. (2001); White (1999); Lewis (2004, 2011, 2017); Stiles (2002); Rahman (2006); Lorch and Mauk (2025).")

# 6 gap
s=base('Literature','Literature 2 / 2 — a comparative mechanism gap',6,'Existing work is deep within cases; the comparison can connect its moving parts.')
# left evidence and right gap
label(s,.9,1.95,2.35,'WHAT WE KNOW',NAVY,PALE_BLUE)
for i,txt in enumerate(['Civil society is internally diverse.','NGO funding can reshape organisational priorities.','Regulation can alter access, strategy and perceived risk.','Associations may support or undermine democratic norms.']):
    bullet(s,1.02,2.49+i*.75,5.30,.52,txt,BLUE,16)
line(s,6.52,2.0,6.52,5.98,LINE,1.2)
label(s,7.0,1.95,2.35,'WHAT IS LESS CLEAR',BANGLA,PALE_GREEN)
for i,txt in enumerate(['Which channels convert action into policy or scrutiny?','When do funding rules narrow or redirect civic voice?','How does the 2024–26 Bangladesh sequence compare with India?','Which differences are contextual, not simply “country effects”?']):
    bullet(s,7.1,2.49+i*.75,5.2,.59,txt,BANGLA,16)
rect(s,.9,5.77,11.6,.58,NAVY,None,True)
textbox(s,1.1,5.92,11.2,.26,'Proposed contribution: compare mechanisms and constraints across India and Bangladesh, 2014–2026.',15,WHITE,True,align=PP_ALIGN.CENTER,margin=0)
add_note(s,"I will build on, rather than replace, detailed country studies. Research on Bangladesh offers rich accounts of NGO diversity, state relations, donor dependence and politicisation. Recent work on India examines civil society and democratic recession, while legal analysis details the effects of foreign-funding regulation. What is less developed is a systematic comparison that links organisational form, regulation and democratic outcomes across India and Bangladesh, especially across Bangladesh’s post-2024 transition and 2026 election. The proposed gap is not that nobody has studied these countries. It is that the mechanisms are often examined separately: mobilisation, funding rules and accountability outcomes are not always compared using a common framework. I will use matched questions, a common period and episode-based analysis to make those mechanisms comparable. Sources: Lewis (2004, 2017); Cawood (2021); Lorch and Mauk (2025); CIVICUS Monitor (2026).")

# 7 questions
s=base('Problem','Research questions and objectives',7,'A tighter main question links civic strategies, conditioning factors and observable outcomes.')
rect(s,.88,1.95,11.58,1.28,NAVY,None,True)
textbox(s,1.16,2.16,11.05,.83,'How do civil-society actors shape democratic accountability and participation in India and Bangladesh, and how do regulation, funding and political context condition their influence?',20,WHITE,True,margin=0)
subs=[('01','Channels','Which routes — mobilisation, monitoring, advocacy, media or litigation — connect civic action to public decisions?'),('02','Conditions','How do legal rules, enforcement and funding structures enable, redirect or constrain those routes?'),('03','Comparison','How do regime context, organisational form and state–society relations explain variation across the cases?')]
for i,(num,ttl,txt) in enumerate(subs):
    x=.9+i*3.92
    rect(s,x,3.66,3.62,1.98,WHITE,LINE,True)
    circle(s,x+.17,3.88,.42,[BLUE,INDIA,BANGLA][i]); textbox(s,x+.17,3.94,.42,.22,num,10,WHITE,True,align=PP_ALIGN.CENTER,margin=0)
    textbox(s,x+.72,3.90,2.55,.30,ttl,17,NAVY,True,margin=0)
    textbox(s,x+.19,4.43,3.22,1.02,txt,14,INK,False,margin=0)
textbox(s,.95,6.16,11.3,.28,'Objectives: map channels · explain constraints · compare outcomes without overclaiming causality.',13,MUTED,True,margin=0)
add_note(s,"My main question asks how civil-society actors shape democratic accountability and participation in India and Bangladesh, and under what conditions their influence is strengthened or constrained. I have tightened the draft question by making the relationship mechanism-focused and by including political context alongside law and funding. The first sub-question asks how influence travels through mobilisation, monitoring, advocacy, media and litigation. The second asks how rules, enforcement and funding structures shape those channels. The third asks why outcomes vary across cases. My objectives are to map relevant actors and episodes, assess changes in civic space and funding, and compare evidence of influence. I will treat civil society as a diverse field rather than a single actor. Sources: research questions developed from the project brief; theory base in Diamond (1994), Warren (2001), Tarrow (2011) and Lorch and Mauk (2025).")

# 8 theory
s=base('Framework','Theory — agency meets political structure',8,'Two complementary lenses help distinguish civic action from its enabling conditions.')
card(s,.92,2.05,5.40,2.95,'STATE–SOCIETY RELATIONS','Who can organise, access institutions and claim representation?\n\nUse: map autonomy, cooperation, brokerage and contestation.',BLUE,WHITE,19,16)
card(s,6.95,2.05,5.40,2.95,'CONTENTIOUS POLITICS','When do networks, opportunities and claims open influence — or invite restriction?\n\nUse: trace mobilisation, responses and shifts over time.',INDIA,WHITE,19,16)
line(s,6.55,2.42,6.75,2.42,NAVY,2)
rect(s,2.2,5.55,8.9,.72,PALE_GREEN,None,True)
textbox(s,2.4,5.77,8.5,.30,'Combined logic: civic influence is relational, strategic and conditional — not automatic.',17,NAVY,True,align=PP_ALIGN.CENTER,margin=0)
add_note(s,"I will combine two theoretical lenses. A state–society relations perspective helps me avoid drawing a rigid boundary between state and civil society. It draws attention to autonomy, cooperation, brokerage and contestation. Contentious-politics theory is useful for tracing how networks mobilise, how political opportunities open or close, and how authorities respond. The first lens helps identify who the actors are and how they relate to institutions. The second helps explain sequences and mechanisms across specific episodes. I will not treat either lens as a universal law. Instead, I will use them as sensitising concepts to guide document analysis, interview questions and case comparison. This combination fits a qualitative design focused on interaction and context. Sources: Lewis (2004, 2011); Tarrow (2011); McAdam, Tarrow and Tilly (2001); Warren (2001).")

# 9 conceptual diagram
s=base('Framework','Conceptual framework — action, pathways, outcomes',9,'Editable diagram: use the arrows as propositions to trace, not as assumed causal effects.')
# boxes in three columns
boxc=rect(s,.83,2.25,3.04,2.62,PALE_BLUE,LINE,True); add_desc(boxc,'Framework input box: regime context, legal rules and enforcement, and funding mix or dependence.')
textbox(s,1.05,2.48,2.58,.34,'CONDITIONS',14,NAVY,True,margin=0)
textbox(s,1.05,2.97,2.55,1.54,'Regime context\nLegal rules & enforcement\nFunding mix / dependence',16,INK,False,margin=0)
boxa=rect(s,4.52,2.25,3.92,2.62,WHITE,LINE,True); add_desc(boxa,'Framework mechanism box: civil society actors and strategies including movements, NGOs, unions, media, legal advocacy, mobilisation, monitoring, brokerage, framing and litigation.')
textbox(s,4.76,2.48,3.40,.34,'CIVIC ACTORS & MECHANISMS',14,NAVY,True,margin=0)
textbox(s,4.76,2.96,3.36,1.62,'Movements · NGOs · unions\nMedia · legal advocates\nMobilise / monitor / broker\nFrame claims / litigate',15,INK,False,margin=0)
boxo=rect(s,9.12,2.25,3.32,2.62,PALE_GREEN,LINE,True); add_desc(boxo,'Framework outcome box: accountability, participation and rights protection.')
textbox(s,9.35,2.48,2.88,.34,'OUTCOMES TO ASSESS',14,NAVY,True,margin=0)
textbox(s,9.35,2.97,2.82,1.54,'Accountability\nParticipation\nRights protection',17,INK,False,margin=0)
# arrows
arr1=line(s,3.92,3.55,4.40,3.55,INDIA,2.4); add_desc(arr1,'Direction of proposed pathway from conditions to civic actors and mechanisms.')
arr2=line(s,8.48,3.55,9.0,3.55,BANGLA,2.4); add_desc(arr2,'Direction of proposed pathway from civic mechanisms to democratic outcomes.')
# feedback and moderating conditions
fb=line(s,2.32,5.15,10.95,5.15,NAVY,1.3); add_desc(fb,'The lower line indicates that contextual conditions shape the pathway across stages.')
line(s,2.32,5.15,2.32,4.98,NAVY,1.3); line(s,10.95,5.15,10.95,4.98,NAVY,1.3)
textbox(s,3.15,5.33,7.2,.29,'Conditioning effects: state regulation and resource dependence shape each mechanism.',14,MUTED,True,align=PP_ALIGN.CENTER,margin=0)
textbox(s,.96,6.28,11.4,.24,'Unit of observation: an episode of civic action, regulatory response and documented outcome.',11,MUTED,False,margin=0)
add_note(s,"This diagram shows the proposed causal logic. First, context includes regime conditions, legal enforcement and the funding mix. These conditions shape what different civic actors can do and which strategies they select. Second, mechanisms include mobilisation, monitoring, brokerage, public claims-making and litigation. Third, the outcomes I will assess are accountability, participation and rights protection. The arrows do not mean that civic action always changes policy. I will look for evidence that an organisation or movement’s intervention reached a decision-maker, altered public scrutiny, broadened participation or contributed to a rights safeguard. I will also examine counter-evidence, including blocked access or policy non-response. The feedback line signals that existing institutions and political context shape each stage. This is an editable diagram made from native PowerPoint shapes. Sources: conceptual synthesis of Diamond (1994), Warren (2001), Tarrow (2011), Lewis (2004) and Lorch and Mauk (2025).")

# 10 propositions
s=base('Framework','Propositions — expectations to test',10,'Each proposition is open to disconfirmation and tied to observable traces.')
props=[('P1','Plural channels','Actors combining mobilisation with monitoring or legal advocacy will have more routes to influence than service delivery alone.'),('P2','Regulatory pressure','Uncertain or costly compliance is expected to redirect strategy, narrow partnerships or encourage self-censorship.'),('P3','Resource dependence','Greater reliance on a single external funding channel may increase vulnerability to regulatory shocks and donor priorities.'),('P4','Context matters','Influence is expected to vary with political openings, state response and organisational ties — not simply civic density.')]
for i,(p,t,b) in enumerate(props):
    x=.9+(i%2)*5.94; y=1.97+(i//2)*2.07
    rect(s,x,y,5.54,1.72,WHITE,LINE,True); label(s,x+.18,y+.15,.55,p,NAVY,PALE_YELLOW)
    textbox(s,x+.88,y+.17,4.30,.34,t,17,NAVY,True,margin=0)
    textbox(s,x+.20,y+.68,5.11,.84,b,14,INK,False,margin=0)
textbox(s,.98,6.31,11.2,.24,'Test with positive and negative evidence; do not infer success from activity alone.',12,MUTED,True,margin=0)
add_note(s,"I will test four expectations rather than present them as results. First, actors that combine mobilisation with monitoring or legal advocacy may have more routes to influence than service delivery alone. Second, uncertain or costly regulation may redirect organisational strategy, narrow partnerships or encourage self-censorship. Third, dependence on a single external funding channel may make an organisation more vulnerable to policy or donor shifts. Fourth, political openings, state response and organisational ties should help explain differences between cases. Each proposition can be contradicted. For example, regulation may be enforced predictably without reducing advocacy, or organisations may maintain influence through domestic alliances. I will look for evidence on both sides and distinguish observed sequence from causal attribution. Sources: hypotheses derived from the framework and scholarship reviewed; particularly Rahman (2006), Stiles (2002), Lewis (2017), Tarrow (2011), Cawood (2021) and Lorch and Mauk (2025).")

# 11 design/cases
s=base('Method','Research design and case selection',11,'Structured-focused comparison; shared questions, contrasting trajectories and regulatory tools.')
# case ribbons
rect(s,.9,2.0,5.55,2.35,PALE_ORANGE,None,True); rect(s,6.78,2.0,5.55,2.35,PALE_GREEN,None,True)
textbox(s,1.18,2.24,2.0,.36,'INDIA',20,INDIA,True,margin=0)
textbox(s,1.18,2.80,4.9,1.10,'2014–2026\nFCRA enforcement and civic action under an established electoral system.',16,INK,False,margin=0)
textbox(s,7.06,2.24,3.3,.36,'BANGLADESH',20,BANGLA,True,margin=0)
textbox(s,7.06,2.80,4.9,1.10,'2014–2026\n2024 uprising, interim rule and 2026 election; FDRA / NGOAB regulation.',16,INK,False,margin=0)
# comparison logic below
card(s,.9,4.73,3.55,1.37,'WHY THESE CASES','Regional / post-colonial context; different trajectories; comparable foreign-funding controls.',BLUE,WHITE,14,12)
card(s,4.88,4.73,3.55,1.37,'UNIT OF ANALYSIS','Episodes of civic action and regulatory response, not countries as unitary actors.',INDIA,WHITE,14,12)
card(s,8.86,4.73,3.55,1.37,'TIME WINDOW','2014–2026 captures a decade of Indian rule changes and the Bangladesh transition/election.',BANGLA,WHITE,14,12)
add_note(s,"I will use a qualitative, structured-focused comparative case study. The comparison is not a claim that the cases are identical or that they form a perfect most-different-systems design. They share regional histories and have legal frameworks for foreign-funded organisations, but their political trajectories and civic landscapes differ. The period 2014 to 2026 gives a manageable window that covers recent regulatory developments in India, the 2024 uprising in Bangladesh, and the 2026 election. My unit of analysis will be episodes in which civic actors make claims or undertake oversight and state actors respond. This lets me compare mechanisms rather than make sweeping claims about national character. I will select episodes using clear criteria: relevance to accountability or participation, availability of documentary traces, and variation in civic strategy. Sources: PRS Legislative Research (2026); Library of Congress (2016); OHCHR (2025); Reuters (2026); IPU Parline (2026).")

# 12 data/methods
s=base('Method','Data and methods — source-to-question fit',12,'Target: a feasible, transparent sample with triangulation across cases and episodes.')
rows=[('Legal & policy texts','RQ2 · what rules say','Acts, amendments, rules, court decisions; compare formal permissions and sanctions.'),('Civic / democracy datasets','Context · trend checks','CIVICUS and Freedom House; use as attributed measures, not causal evidence.'),('Media & episode records','RQ1 · sequence','Reputable outlets, statements, campaign records; reconstruct claims, response and outcome.'),('Expert interviews','RQ1–3 · mechanisms','Purposive 10–14 interviews total; 5–7 per country, with snowball referrals.'),('Analysis','Across questions','Thematic coding + episode timelines; test propositions against confirming and disconfirming traces.')]
for i,(a,b,c) in enumerate(rows):
    y=1.91+i*.84
    rect(s,.83,y,11.68,.70,WHITE,LINE,True)
    textbox(s,1.02,y+.17,2.28,.31,a,14,NAVY,True,margin=0)
    textbox(s,3.34,y+.16,2.22,.32,b,12,BLUE,True,margin=0)
    textbox(s,5.63,y+.12,6.60,.45,c,12.5,INK,False,margin=0)
rect(s,.93,6.26,11.45,.42,PALE_BLUE,None,True)
textbox(s,1.10,6.35,11.1,.20,'Sampling: purposive maximum variation across NGO / movement / media / legal actors; secure informed consent.',11,NAVY,True,align=PP_ALIGN.CENTER,margin=0)
add_note(s,"I will combine document analysis, secondary datasets, media analysis, semi-structured interviews and process tracing. Legal texts answer how the rules are designed and applied. CIVICUS and other democracy datasets provide contextual indicators, which I will quote with their dates and labels. Media reports, public statements and organisational records will help reconstruct selected episodes. I plan ten to fourteen expert interviews in total, ideally five to seven per country, with people from NGOs, movements, media and legal advocacy. Recruitment will be purposive, followed by limited snowball sampling. I will use a shared interview guide and document a sampling log. Analysis will use thematic codes for strategies, constraints, resources, access, state response and outcomes. I will create episode timelines and actively search for disconfirming evidence. Sources: methods plan by the researcher; contextual indicators from CIVICUS Monitor (2026) and Freedom House, Freedom in the World 2026 country reports.")

# 13 operationalization table
s=base('Method','Operationalization — concepts into evidence',13,'Indicators support within-case tracing; they do not create a single “civil society score.”')
# table with shape cells
colx=[.78,3.12,6.42,9.52]; widths=[2.25,3.17,2.96,2.90]
headers=['CONCEPT','INDICATORS','DATA SOURCE','MEASURE / TRACE']
for j,h in enumerate(headers):
    rect(s,colx[j],1.90,widths[j],.43,NAVY,None)
    textbox(s,colx[j]+.09,2.01,widths[j]-.18,.21,h,10,WHITE,True,margin=0)
rows=[
('Civic form & strategy','Actor type; coalition breadth; strategy mix','Organisation records; media; interviews','Describe and compare episodes'),
('Regulatory exposure','Registration / approval rules; inspections; suspensions; reporting','Acts, rules, agency records; legal analysis','Code measure, timing, stated rationale and challenge'),
('Funding structure','Domestic / foreign sources; concentration; sub-grant reliance','Audits, annual reports, interviews (where available)','Qualitative profile; note data gaps'),
('Accountability','Official response; hearing / inquiry; policy or legal change','Campaign trail; records; interviews; media','Trace contribution and alternative explanations'),
('Participation & rights','Access, inclusion, election monitoring, assembly / expression restrictions','CIVICUS; election observer reports; incident records','Compare documented access and restrictions')]
for i,row in enumerate(rows):
    y=2.40+i*.73; bg=WHITE if i%2==0 else 'EEF1F3'
    for j,txt in enumerate(row):
        rect(s,colx[j],y,widths[j],.69,bg,LINE)
        textbox(s,colx[j]+.08,y+.09,widths[j]-.16,.53,txt,11.2,NAVY if j==0 else INK,j==0,margin=0)
add_note(s,"I will define the main concepts before collecting evidence. Civil-society form and strategy will be described by actor type, coalition breadth and the mix of tactics used. Regulatory exposure will include formal requirements and documented enforcement, while keeping government rationale and critics’ concerns distinct. Funding structure will be described where organisations publish information, with missing data recorded rather than inferred. Accountability will be assessed through observable traces such as an official response, hearing, inquiry or policy change, while considering other explanations. Participation and rights will include access, inclusion, election monitoring and documented restrictions on assembly or expression. The table intentionally uses several indicators and sources for each concept. A CIVICUS category is one contextual measure, not a substitute for episode-level evidence. Source frameworks: PRS Legislative Research (2026); CIVICUS Monitor (2026); IPU Parline (2026); Diamond (1994); Cawood (2021).")

# 14 ethics
s=base('Method','Feasibility, ethics and limits',14,'The project is feasible if access, safeguarding and causal claims are carefully bounded.')
col=[(.92,'ACCESS','Remote interviews plus public records; 10–14 expert participants; multilingual support if needed.',BLUE), (4.90,'SAFETY','Informed consent; no collection of unnecessary identifiers; encrypted storage; opt-out at any time.',BANGLA),(8.88,'POSITIONALITY','Bangladeshi student based in Germany; reflect on access, language, proximity and assumptions.',INDIA)]
for x,t,b,c in col: card(s,x,2.03,3.53,2.20,t,b,c,WHITE,16,14)
rect(s,.92,4.74,11.48,1.15,PALE_YELLOW,None,True)
textbox(s,1.18,4.95,10.95,.70,'Limit: small-N evidence supports mechanism-based inference, not a universal causal estimate.\nMitigation: triangulate sources, compare negative cases, and report uncertainty.',16,NAVY,True,margin=0)
add_note(s,"I will design the project around feasible and ethical access. Interviews will be remote where appropriate, and I will not include people whose participation creates unacceptable risk. Before each interview, I will explain the study, obtain informed consent and offer anonymity or attribution choices. I will collect only necessary personal data, store recordings securely and follow university ethics procedures. As a Bangladeshi student studying in Germany, I have relevant language and social knowledge, but this position can shape access and interpretation. I will keep a reflexive research log and distinguish my assumptions from interview evidence. There is also a causal-inference limitation: a two-case qualitative study cannot estimate a universal effect. I will make narrower mechanism-based claims, triangulate sources, and describe uncertainty and counter-evidence. Sources: ethical design is a proposed protocol; current country context sources in notes for slides 2 and 4.")

# 15 timeline + contribution
s=base('Plan','Work plan and expected contribution',15,'A realistic 12-month thesis sequence; timings can shift with ethics approval and interview access.')
# gantt editable
months=['M1','M2','M3','M4','M5','M6','M7','M8','M9','M10','M11','M12']
left=3.42; cw=.48
for i,m in enumerate(months): textbox(s,left+i*cw,1.88,cw,.22,m,9,MUTED,True,align=PP_ALIGN.CENTER,margin=0)
line(s,left,2.17,left+12*cw,2.17,LINE,.8)
tasks=[('Review & refine',0,2,BLUE),('Ethics & pilot',1,2,INDIA),('Documents / legal coding',2,4,NAVY),('Interviews & episode tracing',4,3,BANGLA),('Analysis & comparison',7,2,BLUE),('Draft, revise, submit',9,3,INDIA)]
for i,(name,start,dur,c) in enumerate(tasks):
    y=2.37+i*.53
    textbox(s,.94,y+.07,2.30,.25,name,12,INK,True,margin=0)
    bar=rect(s,left+start*cw,y,dur*cw,.31,c,None,True); add_desc(bar,f'Gantt task bar: {name}; planned duration {dur} months, from month {start+1} through month {start+dur}.')
# contribution block
rect(s,9.78,2.25,2.57,3.46,PALE_BLUE,None,True)
textbox(s,10.02,2.50,2.1,.34,'EXPECTED VALUE',14,NAVY,True,margin=0)
textbox(s,10.02,3.00,2.08,2.33,'Academic\nA mechanism-based comparison across two South Asian cases.\n\nPractical\nEvidence on how funding rules and civic strategies interact.',13,INK,False,margin=0)
textbox(s,.98,5.84,8.30,.58,'Deliverables: thesis chapter on law and funding; two episode narratives; comparative explanation with transparent limits.',13,MUTED,True,margin=0)
add_note(s,"I will organise the thesis into a twelve-month plan. The first two months focus on literature and refining the question. Ethics approval and a pilot guide follow early, before substantive interviews. Months three to six cover legal and documentary analysis. Interviews and episode tracing are planned for months five to seven, allowing some overlap. I will reserve months eight and nine for coding and comparison, then use the final quarter for drafting, revision and submission. This timeline assumes access to public documents and a modest interview sample. The expected academic contribution is a mechanism-based comparison of how civil society affects accountability and participation under differing political contexts. The practical contribution is a clearer account of how funding and regulation interact with civic strategies. These are planned contributions, not outcomes already established. Sources: project schedule is a planning assumption; legal and political context cited on slides 4 and 11.")

# 16 references
s=base('Plan','Selected sources and image credits',16,'Full APA 7 list and verification log accompany the editable presentation.')
# 2 columns of short citations (academic works + primary evidence)
left_refs=[
'Diamond, L. (1994). Rethinking civil society. Journal of Democracy, 5(3), 4–17. doi:10.1353/jod.1994.0041',
'Edwards, M. (2004). Civil society. Polity.',
'Lewis, D. (2004). On the difficulty of studying “civil society”. Contributions to Indian Sociology, 38(3), 299–322. doi:10.1177/006996670403800301',
'Lewis, D. (2011). Bangladesh: Politics, economy and civil society. Cambridge University Press.',
'Lewis, D. (2017). Organising and representing the poor in a clientelistic democracy. Journal of Development Studies, 53(10), 1545–1567. doi:10.1080/00220388.2017.1279732',
'Lorch, J., & Mauk, M. (2025). Civil society, public support, and democratic recession in India, Indonesia, and the Philippines. Democratization. doi:10.1080/13510347.2025.2464902',
'McAdam, D., Tarrow, S., & Tilly, C. (2001). Dynamics of contention. Cambridge University Press.',
'Rahman, S. (2006). Development, democracy and the NGO sector. Journal of Developing Societies, 22(4), 451–473. doi:10.1177/0169796X06072650',
'Tarrow, S. (2011). Power in movement (3rd ed.). Cambridge University Press.'
]
right_refs=[
'Warren, M. E. (2001). Democracy and association. Princeton University Press.',
'White, S. C. (1999). NGOs, civil society, and the state in Bangladesh. Development and Change, 30(2), 307–326. doi:10.1111/1467-7660.00119',
'Stiles, K. W. (2002). International support for NGOs in Bangladesh. World Development, 30(5), 835–846. doi:10.1016/S0305-750X(02)00012-8',
'Tasnim, F. (2021). Civil society in Bangladesh: Vibrant but not vigilant. Springer. doi:10.1007/978-981-33-4404-4',
'Cawood, S. (2021). Limits to and opportunities for scaling participation. Environment and Urbanization, 33(2), 396–412. doi:10.1177/09562478211026253',
'OHCHR. (2025, Feb 12). Fact-finding report: Bangladesh protests, July–August 2024.',
'CIVICUS Monitor. (2026). People power under attack 2026; India and Bangladesh country assessments.',
'PRS Legislative Research. (2026). Foreign Contribution (Regulation) Amendment Bill, 2026; Amendment Rules, 2026.',
'IPU Parline. (2026). Bangladesh: February 2026 parliamentary election.'
]
textbox(s,.83,1.94,5.86,.23,'ACADEMIC WORKS',10,NAVY,True,margin=0)
textbox(s,6.87,1.94,5.65,.23,'ADDITIONAL EVIDENCE & METHODS',10,NAVY,True,margin=0)
for i,txt in enumerate(left_refs):
    y=2.28+i*.47
    textbox(s,.88,y,5.70,.43,txt,9.5,INK,False,margin=0)
for i,txt in enumerate(right_refs):
    y=2.28+i*.47
    textbox(s,6.91,y,5.57,.43,txt,9.5,INK,False,margin=0)
line(s,.88,6.63,12.44,6.63,LINE,.8)
textbox(s,.92,6.72,11.35,.18,'Images: no external photographs used. Diagrams, timelines and case markers are editable native PowerPoint shapes; no image credits required.',8.7,MUTED,False,margin=0)
add_note(s,"This slide lists selected sources used in the presentation. The companion reference file provides the complete APA 7 references, including DOI or source URLs. I have used only sources that could be verified during preparation. The verification log also records which claims are contested or based on a particular organisation’s assessment. I did not use external photographs, so there are no image licenses to claim. All diagrams and the timeline are native PowerPoint shapes and remain editable. Three questions I expect are: Why compare these cases? Because they share some regional and regulatory context but differ in political trajectory. How will I handle causality? I will make bounded mechanism-based claims and triangulate. How will I reach participants? Through purposive outreach to public-facing experts and referrals, with remote options and safeguarding. Sources and reference details are in the companion files; image credit: none, no external image used.")

# Ensure metadata
prs.core_properties.title='Civil Society and Democratic Change in South Asia: A Comparative Research Design on India and Bangladesh'
prs.core_properties.subject='Master’s research design proposal, not findings'
prs.core_properties.author='Md Mehedi Hasan Moon'
prs.core_properties.keywords='civil society, India, Bangladesh, democratization, research design'
prs.save(OUT)
print(f'Wrote {OUT} ({OUT.stat().st_size} bytes; {len(prs.slides)} slides)')
