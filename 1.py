"""3-slide 2Tx advantages — cost-down focus, premium layout."""
from pptx import Presentation
from pptx.util import Inches,Pt,Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN,MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn

prs=Presentation()
prs.slide_width=Inches(13.333);prs.slide_height=Inches(7.5)
LAY=prs.slide_layouts[6]
I=lambda v:Inches(v)

# Color system
D0=RGBColor(0x0F,0x17,0x2A);WH=RGBColor(0xFF,0xFF,0xFF)
BG=RGBColor(0xF8,0xF9,0xFC);GY=RGBColor(0x94,0xA3,0xB8)
GN=RGBColor(0x10,0xB9,0x81);BL=RGBColor(0x3B,0x82,0xF6)
OR=RGBColor(0xF5,0x9E,0x0B);RD=RGBColor(0xEF,0x44,0x44)
PR=RGBColor(0x8B,0x5C,0xF6);DK=RGBColor(0x1E,0x29,0x3B)
GR=RGBColor(0x64,0x74,0x8B);BD=RGBColor(0xE2,0xE6,0xEC)
GN2=RGBColor(0x06,0x8D,0x5A);W=prs.slide_width;H=prs.slide_height

def B(s,l,t,w,h,f):sh=s.shapes.add_shape(MSO_SHAPE.RECTANGLE,l,t,w,h);sh.fill.solid();sh.fill.fore_color.rgb=f;sh.line.fill.background()
def T(s,l,t,w,h,tx,sz,c,b=0,a=PP_ALIGN.LEFT):
    tb=s.shapes.add_textbox(l,t,w,h);tf=tb.text_frame;tf.word_wrap=True
    p=tf.paragraphs[0];p.text=tx;p.font.size=sz;p.font.color.rgb=c;p.font.bold=b
    p.font.name='Arial';p.alignment=a
def PH(s,l,t,w,h,label=""):
    sh=s.shapes.add_shape(MSO_SHAPE.RECTANGLE,l,t,w,h)
    sh.fill.solid();sh.fill.fore_color.rgb=RGBColor(0xF1,0xF5,0xF9)
    sh.line.color.rgb=RGBColor(0xCB,0xD5,0xE1);sh.line.width=Pt(1);sh.line.dash_style=2
    if label:T(s,l+I(0.1),t+h-I(0.26),w-I(0.2),I(0.2),label,Pt(6.5),GY,a=PP_ALIGN.CENTER)

def top_bar(s,title,sub,slide_num):
    B(s,0,0,W,I(0.95),D0)
    T(s,I(0.55),I(0.12),I(8.5),I(0.4),title,Pt(17),WH,1)
    T(s,I(0.55),I(0.52),I(8.5),I(0.25),sub,Pt(8),GY)
    T(s,I(10.5),I(0.12),I(2.5),I(0.2),f"{slide_num} / 3",Pt(8),GY,a=PP_ALIGN.RIGHT)

def pill_label(s,l,t,w,h,tx,c,c_bg):
    p=s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,l,t,w,h)
    p.fill.solid();p.fill.fore_color.rgb=c_bg;p.line.fill.background()
    tf=p.text_frame;tf.word_wrap=False
    pp=tf.paragraphs[0];pp.text=tx;pp.font.size=Pt(7.5);pp.font.color.rgb=c
    pp.font.bold=1;pp.font.name='Arial';pp.alignment=PP_ALIGN.CENTER

def big_number_block(s,x,y,num,label,clr):
    """Large KPI number + label"""
    T(s,x,y,I(2.3),I(0.4),num,Pt(22),clr,1)
    T(s,x,y+I(0.32),I(2.3),I(0.3),label,Pt(7.5),GR)

# ═══════════════════ SLIDE 1: Cost-Down Overview ═══════════════════
S1=prs.slides.add_slide(LAY);B(S1,0,0,W,H,BG)
top_bar(S1,"2Tx Module — Cost-Down Impact Summary",
        "Component elimination · BOM reduction · Assembly simplification  |  N915 Baseline → 2Tx Proposed","1")

# ── KPI strip ──
KPIS=[("−35%","Estimated BOM\nCost Reduction",GN2),("−6","Eliminated\nPart Numbers",BL),
      ("−3","Assembly\nStations Removed",OR),("−2","Sealing\nGaskets Saved",PR)]
for i,(val,label,clr)in enumerate(KPIS):
    x=I(0.55)+I(3.15)*i
    B(S1,x,I(1.15),I(2.9),I(0.95),WH)
    B(S1,x,I(1.15),I(2.9),I(0.045),clr)
    T(S1,x+I(0.2),I(1.22),I(2.5),I(0.4),val,Pt(24),clr,1)
    T(S1,x+I(0.2),I(1.6),I(2.5),I(0.4),label,Pt(8),GR)

# ── Left: BOM waterfall ──
T(S1,I(0.55),I(2.35),I(6),I(0.22),"▎BOM Cost Breakdown — Part-Level Comparison",Pt(10),DK,1)

BOM_DATA=[
    ["部件 / Part","Baseline\nN915","Proposed\n2Tx","Δ Cost","备注"],
    ["DS Module Assembly","1 set","0","−100%","Eliminated"],
    ["DS Controller PCB","1 pc","0","−100%","Merged to MB"],
    ["IR Window + Trim","1 set","0","−100%","Deco eliminated"],
    ["Tx Module","1 pc","2 pcs","+1 pc","Dual Tx"],
    ["Sealing Gasket","3 pcs","1 pc","−2 pcs","Single seal ring"],
    ["FPC Cable (DS-PCBA)","1 pc","0","−100%","Not needed"],
    ["Mounting Brackets","2 pcs","1 pc","−1 pc","Unified carrier"],
    ["Assembly Screws","14 pcs","8 pcs","−6 pcs","Less parts"],
    ["Dock Interface","Custom","Standard","Simplify","Reuse baseline"],
]
rows=len(BOM_DATA);cols=len(BOM_DATA[0])
cw=[I(1.5),I(1.0),I(1.0),I(1.0),I(1.6)]
tw=sum(cw,Emu(0))
ts=S1.shapes.add_table(rows,cols,I(0.55),I(2.65),tw,I(0.32)*rows)
tb=ts.table
for ci,cwv in enumerate(cw):tb.columns[ci].width=cwv
for ri in range(rows):tb.rows[ri].height=I(0.32)
for ri,row in enumerate(BOM_DATA):
    for ci,cell_text in enumerate(row):
        cell=tb.cell(ri,ci);cell.text=""
        p=cell.text_frame.paragraphs[0];p.text=cell_text
        p.font.name='Arial';p.font.size=Pt(7)if ri==0 else Pt(6.8)
        p.font.color.rgb=WH if ri==0 else DK;p.font.bold=ri==0
        p.alignment=PP_ALIGN.LEFT
        cell.vertical_anchor=MSO_ANCHOR.MIDDLE
        cell.margin_left=Pt(3);cell.margin_right=Pt(3)
        cell.margin_top=Pt(1);cell.margin_bottom=Pt(1)
        if ri==0:cell.fill.solid();cell.fill.fore_color.rgb=D0
        elif ri%2==1:cell.fill.solid();cell.fill.fore_color.rgb=WH
        else:cell.fill.solid();cell.fill.fore_color.rgb=RGBColor(0xF8,0xFA,0xFC)
        if ci==3 and ri>0:
            p.font.color.rgb=GN2 if "−" in cell_text or "Eliminated" in cell_text else OR

# ── Right: Cost comparison bars ──
rx=I(7.3)
T(S1,rx,I(2.35),I(5.5),I(0.22),"▎Per-Unit Cost Comparison",Pt(10),DK,1)
B(S1,rx,I(2.65),I(5.5),I(1.1),WH)
PH(S1,rx+I(0.15),I(2.75),I(5.2),I(0.9),"[  Cost waterfall chart:\n  N915 Baseline $XX  →  2Tx Proposed $XX\n  Bar chart showing -35% reduction  ]")

# ── Bottom: Summary ──
B(S1,I(0.55),I(4.15),I(12.2),I(0.48),WH)
B(S1,I(0.55),I(4.15),I(0.04),I(0.48),GN2)
T(S1,I(0.8),I(4.22),I(11.8),I(0.35),"Cost-Down Levers: ① DS module full elimination (largest single saving)  →  ② PCBA consolidation (merge DS controller to mainboard)  →  ③ Simplified IPX sealing (3 gaskets → 1)  →  ④ Reduced assembly stations (5 → 2)",Pt(8),DK)

# ── Bottom: Space x Cost cross-benefit ──
BENEFITS=[
    ("91.2 cm³","Freed Chassis\nVolume",GN2),
    ("279.0 mL","Effective Tank\nCapacity",BL),
    ("+12–18%","Battery Space\nExpansion",PR),
    ("0","Top Surface\nOpenings",GN2),
    ("4 trimmed","Decorative\nParts Removed",OR),
]
for i,(val,label,clr)in enumerate(BENEFITS):
    x=I(0.55)+I(2.5)*i
    T(S1,x,I(4.85),I(2.2),I(0.32),val,Pt(18),clr,1)
    T(S1,x,I(5.15),I(2.2),I(0.3),label,Pt(7),GR)

# ═══════════════════ SLIDE 2: Structural Detail ═══════════════════
S2=prs.slides.add_slide(LAY);B(S2,0,0,W,H,BG)
top_bar(S2,"2Tx Module — Key Structural Advantages Breakdown",
        "Stacking · Sealing · PCBA · Assembly  |  Each lever contributes to both cost-down and performance gain","2")

CARDS=[
    ("Stacking &\nBattery","Dual Tx aligned vertically\nfrees former DS volume for\nbattery cells in rectangular\nlayout.\n→  +12–18% battery within\n   same chassis envelope\n→  Eliminates L-shape\n   constraint of baseline","[  Cross-section: Baseline L-shape\n  battery vs 2Tx full rectangle  ]",GN2,
     [("−3","Assembly\nStations",GN2),("+12–18%","Battery\nCapacity",BL)]),
    ("IPX Sealing\nSimplification","3 gaskets → 1 continuous\nseal ring. No DS window\npenetration on top shell.\n→  Fewer leak paths = higher\n   IPX5 first-pass yield\n→  Gasket BOM cost −67%\n→  Reduced validation cycles","[  Sealing path overlay:\n  Baseline 3-gasket vs 2Tx 1-ring  ]",BL,
     [("3→1","Sealing\nGaskets",BL),("−67%","Gasket\nBOM Cost",GN2)]),
    ("PCBA &\nHardware","DS controller PCB + FPC\neliminated. Tx drivers\nintegrated to mainboard.\n→  −1 PCB, −1 FPC, −2\n   board-to-board connectors\n→  Simplified EMI grounding\n→  Lower BOM + less test","[  PCB architecture diagram:\n  Baseline split vs 2Tx unified  ]",PR,
     [("2→1","PCB\nCount",PR),("−3","Connectors\nSaved",GN2)]),
]
for i,(title,desc,img,clr,kpis)in enumerate(CARDS):
    x=I(0.55)+I(4.25)*i;y=I(1.2);w=I(4.05)
    B(S2,x,y,w,I(4.1),WH)
    B(S2,x,y,w,I(0.05),clr)
    # title pill
    pill_label(S2,x+I(0.18),y+I(0.15),I(1.3),I(0.45),title,clr,RGBColor(0xF0,0xFD,0xF5)if clr==GN2 else RGBColor(0xEF,0xF6,0xFF))
    T(S2,x+I(1.6),y+I(0.2),I(2.2),I(0.7),desc,Pt(7.2),DK)
    PH(S2,x+I(0.15),y+I(1.1),w-I(0.3),I(1.4),img)
    # KPIs
    for j,(val,lbl,kc)in enumerate(kpis):
        kx=x+I(0.15)+I(1.85)*j
        T(S2,kx,y+I(2.7),I(1.7),I(0.3),val,Pt(16),kc,1)
        T(S2,kx,y+I(2.98),I(1.7),I(0.3),lbl,Pt(7),GR)

# ── Bottom: DFM summary ──
B(S2,I(0.55),I(5.55),I(12.2),I(0.7),WH)
T(S2,I(0.8),I(5.65),I(11.8),I(0.22),"DFM Impact Summary",Pt(9),DK,1)
DFM=[("3→1","Gaskets",GN2),("2→1","PCB",BL),("5→2","Assembly\nStations",PR),
     ("Full→Single","Teardown\nDirection",OR),("−6","Screws",GN2)]
for i,(val,label,clr)in enumerate(DFM):
    x=I(0.55)+I(2.5)*i
    T(S2,x,I(5.95),I(2.2),I(0.3),val,Pt(15),clr,1)
    T(S2,x,I(6.2),I(2.2),I(0.25),label,Pt(7.5),GR)

# ═══════════════════ SLIDE 3: ID & Surface + Total Impact ═══════════════════
S3=prs.slides.add_slide(LAY);B(S3,0,0,W,H,BG)
top_bar(S3,"2Tx Module — ID Simplification & Total Cost Impact",
        "Top surface integrity · Decorative part elimination · Front symmetry  |  Combined cost-down estimate","3")

# 3 cards
ID_CARDS=[
    ("Top Surface\nIntegrity","Zero openings on A-surface.\nEnables transparent cover\nconcept. Eliminates IR\nwindow + surrounding gasket.\nDust trap risk eliminated.\n→  Cleaner CMF expression\n→  No optical alignment req.","[  ID rendering comparison:\n  Baseline top cutouts vs 2Tx clean shell  ]",GN2),
    ("Deco Parts\nEliminated","IR-transparent cover lens,\nchrome ring, DS bezel, and\nmounting clips all removed.\n→  −4 trim part numbers\n→  −1 CMF color match\n→  Reduced supplier chain","[  Exploded view:\n  Removed decorative parts highlighted  ]",BL),
    ("Front Symmetry\nRestored","Dual Tx enables bilateral\nvisual balance on front\nfascia. Single DS created\nasymmetric weighting.\n→  Consistent gap/flush\n   both sides\n→  Mirror toolpath possible","[  Front elevation overlay:\n  Asymmetric baseline vs 2Tx symmetric  ]",PR),
]
for i,(title,desc,img,clr)in enumerate(ID_CARDS):
    x=I(0.55)+I(4.25)*i;y=I(1.2);w=I(4.05)
    B(S3,x,y,w,I(3.5),WH)
    B(S3,x,y,w,I(0.05),clr)
    pill_label(S3,x+I(0.18),y+I(0.15),I(1.2),I(0.42),title,clr,RGBColor(0xF0,0xFD,0xF5)if clr==GN2 else RGBColor(0xEF,0xF6,0xFF))
    T(S3,x+I(1.5),y+I(0.18),I(2.3),I(1.05),desc,Pt(7.2),DK)
    PH(S3,x+I(0.15),y+I(1.3),w-I(0.3),I(1.8),img)
    # bottom KPIs
    T(S3,x+I(0.15),y+I(3.25),w-I(0.3),I(0.2),"ID Impact: −4 trim parts · 0 top openings · restored symmetry",Pt(7),clr)

# ── Total Cost-Down Estimate ──
B(S3,I(0.55),I(5.0),I(12.2),I(2.2),D0)
T(S3,I(0.8),I(5.12),I(11.5),I(0.28),"2Tx Total Cost-Down Estimate",Pt(13),WH,1)
T(S3,I(0.8),I(5.42),I(11.5),I(0.2),"Parts elimination + PCBA consolidation + assembly simplification + sealing simplification",Pt(8),GY)

# Big number
T(S3,I(0.8),I(5.75),I(3.5),I(0.55),"−35%",Pt(44),GN2,1)
T(S3,I(3.5),I(5.85),I(3),I(0.35),"Estimated Per-Unit\nBOM + Assembly Cost",Pt(10),WH)

# Pill breakdowns
COST_ITEMS=[
    ("−100%","DS Module Assembly",GN2),
    ("−100%","DS Controller PCB",BL),
    ("−100%","Decorative Trim Set",PR),
    ("−67%","Sealing Gasket Kit",OR),
    ("−43%","Assembly Labor",GN2),
    ("−30%","Mounting Hardware",BL),
]
for i,(pct,label,clr)in enumerate(COST_ITEMS):
    x=I(6.5)+I(1.1)*(i%3);y=I(5.75)+I(0.55)*(i//3)
    T(S3,x,y,I(1.0),I(0.22),pct,Pt(13),clr,1)
    T(S3,x,y+I(0.22),I(1.0),I(0.28),label,Pt(6.5),GY)

T(S3,I(0.8),I(6.65),I(5.5),I(0.3),"注：以上为工程估算，最终成本以采购议价及量产验证为准",Pt(7.5),GY)

# ── SAVE ──
out=r"D:\edge_dowloads\2tx-advantages-costdown.pptx"
prs.save(out)
print(f"OK → {out}  ({len(prs.slides)} slides)")
