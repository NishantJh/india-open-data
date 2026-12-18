import json, re, pandas as pd, openpyxl
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor as C
from pptx.chart.data import CategoryChartData, BubbleChartData
from pptx.enum.chart import XL_CHART_TYPE as T, XL_LEGEND_POSITION, XL_TICK_LABEL_POSITION, XL_MARKER_STYLE
from pptx.enum.shapes import MSO_SHAPE as M
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from lxml import etree
S='/home/claude/handoff/deck/series/'
NAVY=C(0x14,0x2B,0x57); BLUE=C(0x1F,0x6F,0xB5); TEAL=C(0x0E,0x9A,0x8F); RUST=C(0xD0,0x5A,0x1F); GOLD=C(0xE0,0x8A,0x5B); PURP=C(0x5B,0x8F,0xC7)
GREY=C(0x59,0x59,0x59); LG=C(0xF2,0xF5,0xF9); MG=C(0xD6,0xDD,0xE8); RED=RUST; GREEN=TEAL; WHITE=C(255,255,255)
VIOL=C(0x6B,0x4C,0xA8); AMB=C(0xE0,0xA1,0x18); DT=C(0x0A,0x6B,0x63); LT=C(0x5C,0xC5,0xBA); DR=C(0x9C,0x3F,0x12)
PAL=[BLUE,TEAL,RUST,NAVY,GOLD,PURP]
P=Presentation(); P.slide_width=Inches(13.333); P.slide_height=Inches(7.5); BL=P.slide_layouts[6]
CH=['Macro','Fed','RBI','Global equities','India equities','Bonds','Rupee & liquidity','Outlook']
NS='http://schemas.openxmlformats.org/presentationml/2006/main'
SMALL={'a','an','the','and','or','but','of','in','on','at','to','for','vs','by','as','from','with','than','into','near','over','not','yet'}
KEEP={'bp','pp','y/y','q/q','x','tn','cr','bn','m/m'}
def cap(t):
    t=t.replace('; ',', ').replace(';',',')
    for i,ch in enumerate(t):
        if ch.isalpha(): return t[:i]+ch.upper()+t[i+1:]
        if ch.isdigit(): return t
    return t
def tcase(t):
    t=t.replace('; ',', ')
    out=[]
    for i,w in enumerate(t.split(' ')):
        m=re.match(r"^([^A-Za-z0-9]*)([A-Za-z].*)$",w)
        if not m or w.lower() in KEEP or (m and any(c.isupper() for c in m.group(2)[1:])) or any(c.isdigit() for c in w) or '/' in w: out.append(w); continue
        pre,core=m.groups()
        if i>0 and core.lower() in SMALL: out.append(pre+core)
        else: out.append(pre+core[0].upper()+core[1:])
    return ' '.join(out)

def txt(s,x,y,w,h,t,sz=12,b=False,c=GREY,al=None,anchor=None,font='Calibri'):
    tb=s.shapes.add_textbox(Inches(x),Inches(y),Inches(w),Inches(h)); tf=tb.text_frame; tf.word_wrap=True
    tf.margin_left=tf.margin_right=Inches(0.04); tf.margin_top=tf.margin_bottom=Inches(0.02)
    if anchor: tf.vertical_anchor=anchor
    for i,l in enumerate(t if isinstance(t,list) else [t]):
        p=tf.paragraphs[0] if i==0 else tf.add_paragraph(); r=p.add_run(); r.text=cap(l) if not l.startswith('• ') else '• '+cap(l[2:])
        r.font.size=Pt(sz); r.font.bold=b; r.font.color.rgb=c; r.font.name=font
        if al: p.alignment=al
    return tb
def box(s,x,y,w,h,fill=LG,line=None,shape=M.ROUNDED_RECTANGLE,adj=0.08):
    sh=s.shapes.add_shape(shape,Inches(x),Inches(y),Inches(w),Inches(h))
    sh.fill.solid(); sh.fill.fore_color.rgb=fill
    if line: sh.line.color.rgb=line; sh.line.width=Pt(0.75)
    else: sh.line.fill.background()
    sh.shadow.inherit=False
    if shape==M.ROUNDED_RECTANGLE: sh.adjustments[0]=adj
    return sh
def label(sh,t,sz=12,b=True,c=WHITE,al=PP_ALIGN.CENTER,wrap=True):
    tf=sh.text_frame; tf.word_wrap=wrap; tf.margin_left=tf.margin_right=Inches(0.05); tf.margin_top=tf.margin_bottom=Inches(0.02); tf.vertical_anchor=MSO_ANCHOR.MIDDLE
    lines=t if isinstance(t,list) else [t]
    for i,l in enumerate(lines):
        p=tf.paragraphs[0] if i==0 else tf.add_paragraph(); p.alignment=al; r=p.add_run(); r.text=cap(l); r.font.size=Pt(sz); r.font.bold=b; r.font.color.rgb=c; r.font.name='Calibri'
def icon(s,x,y,sym,col=NAVY,d=0.5,sz=16):
    o=box(s,x,y,d,d,col,shape=M.OVAL); label(o,sym,sz); return o
def kpi(s,x,y,w,h,val,lab,col=BLUE,sym=None):
    box(s,x,y,w,h,WHITE,MG); a=box(s,x,y,0.07,h,col,shape=M.RECTANGLE)
    off=0.12
    if sym: icon(s,x+0.15,y+(h-0.42)/2,sym,col,0.42,13); off=0.65
    av=w-off-0.1; base=20 if h>0.9 else 17; fs=max(10,min(base,int(av*72/(0.52*max(len(val),1)))))
    txt(s,x+off,y+0.04,w-off-0.05,h*0.5,val,fs,True,col,anchor=MSO_ANCHOR.MIDDLE)
    txt(s,x+off,y+h*0.5,w-off-0.05,h*0.5,lab,10.5,False,GREY)
def bul(s,x,y,w,h,head,items,col=NAVY,sz=11.5,sym=None):
    box(s,x,y,w,h,LG)
    if sym: icon(s,x+0.1,y+0.08,sym,col,0.34,11); txt(s,x+0.5,y+0.08,w-0.6,0.35,head,13,True,col)
    else: txt(s,x+0.12,y+0.08,w-0.2,0.35,head,13,True,col)
    txt(s,x+0.12,y+0.5,w-0.24,h-0.55,['• '+i for i in items],sz)
def trans(s,kind):
    el={'fade':'<p:fade/>','push':'<p:push dir="l"/>','wipe':'<p:wipe dir="l"/>','cover':'<p:cover dir="l"/>','split':'<p:split orient="horz" dir="out"/>'}[kind]
    tr=etree.fromstring(f'<p:transition xmlns:p="{NS}" spd="med">{el}</p:transition>')
    root=s._element; cm=root.find('{%s}clrMapOvr'%NS); idx=list(root).index(cm)+1 if cm is not None else len(root)
    root.insert(idx,tr)
NUM=[0]
def slide(ch,title,sub,src,link=None,tr='fade'):
    title=tcase(title); src=src.replace('; ',' | ')
    s=P.slides.add_slide(BL); NUM[0]+=1
    x=0.5; w=12.33/len(CH)
    for i,n in enumerate(CH):
        p=box(s,0.5+i*w,0.14,w-0.06,0.26,NAVY if i==ch else LG,shape=M.ROUNDED_RECTANGLE,adj=0.5); label(p,n,9,i==ch,WHITE if i==ch else GREY)
    txt(s,0.5,0.5,12.3,0.85,title,22,True,NAVY,anchor=MSO_ANCHOR.MIDDLE)
    txt(s,0.5,1.33,12.3,0.35,sub,12.5,False,BLUE)
    box(s,0.5,1.7,12.33,0.025,RUST,shape=M.RECTANGLE)
    txt(s,0.5,7.0,11.6,0.3,'Source: '+src,8.5,False,GREY); txt(s,12.2,7.0,0.65,0.3,str(NUM[0]),9,True,NAVY,PP_ALIGN.RIGHT)
    trans(s,tr); return s
def chart(s,kind,cats,series,x,y,w,h,title,fmt='0.0',lbl=False,legend=True,cols=None,ymin=None,ymax=None,ytitle=None):
    title=tcase(title); cats=[cap(str(c)) for c in cats]
    cd=CategoryChartData(); cd.categories=cats
    for n,v in series.items(): cd.add_series(cap(n),[None if (a is None or pd.isna(a)) else float(a) for a in v])
    ch=s.shapes.add_chart(kind,Inches(x),Inches(y),Inches(w),Inches(h),cd).chart
    ch.font.size=Pt(10); ch.font.name='Calibri'; ch.font.color.rgb=GREY
    ch.has_title=True; ch.chart_title.text_frame.text=title; r=ch.chart_title.text_frame.paragraphs[0].runs[0]; r.font.size=Pt(12); r.font.bold=True; r.font.color.rgb=NAVY
    ch.chart_title.include_in_layout=False
    ch.has_legend=legend and len(series)>1
    if ch.has_legend: ch.legend.position=XL_LEGEND_POSITION.BOTTOM; ch.legend.include_in_layout=False; ch.legend.font.size=Pt(10)
    va=ch.value_axis; va.major_gridlines.format.line.color.rgb=MG; va.format.line.fill.background(); va.tick_labels.number_format=fmt; va.tick_labels.number_format_is_linked=False
    if ymin is not None: va.minimum_scale=ymin
    if ymax is not None: va.maximum_scale=ymax
    if ytitle: va.has_title=True; va.axis_title.text_frame.text=ytitle; va.axis_title.text_frame.paragraphs[0].runs[0].font.size=Pt(9)
    ch.category_axis.format.line.color.rgb=MG; ch.category_axis.tick_label_position=XL_TICK_LABEL_POSITION.LOW
    cl=cols or PAL
    for i,se in enumerate(ch.plots[0].series):
        if kind==T.LINE: se.format.line.color.rgb=cl[i%6]; se.format.line.width=Pt(1.5); se.smooth=False; se.marker.style=XL_MARKER_STYLE.NONE
        else: se.format.fill.solid(); se.format.fill.fore_color.rgb=cl[i%6]
    if kind==T.COLUMN_CLUSTERED: ch.plots[0].gap_width=60
    if lbl:
        va.visible=False; va.has_major_gridlines=False
        pl=ch.plots[0]; pl.has_data_labels=True; dl=pl.data_labels; dl.font.size=Pt(9); dl.number_format=fmt; dl.number_format_is_linked=False
    if kind==T.LINE and len(cats)>14:
        ca=ch.category_axis._element
        for tag in('tickLblSkip','tickMarkSkip'):
            e=etree.SubElement(ca,'{http://schemas.openxmlformats.org/drawingml/2006/chart}'+tag); e.set('val',str(max(1,len(cats)//9)))
    return ch
def table(s,x,y,w,rows,colw,sz=10.5,rh=0.34,head=NAVY):
    n=len(rows); m=len(rows[0]); gt=s.shapes.add_table(n,m,Inches(x),Inches(y),Inches(w),Inches(rh*n)); t=gt.table
    tblPr=gt._element.graphic.graphicData.tbl.tblPr; tblPr.set('bandRow','0'); tblPr.set('firstRow','0')
    for j,cw in enumerate(colw): t.columns[j].width=Inches(cw)
    for i,r in enumerate(rows):
        t.rows[i].height=Inches(rh)
        for j,v in enumerate(r):
            c=t.cell(i,j); c.margin_left=c.margin_right=Inches(0.06); c.margin_top=c.margin_bottom=Inches(0.02); c.vertical_anchor=MSO_ANCHOR.MIDDLE
            colr=None
            if isinstance(v,tuple): v,colr=v
            c.text=cap(str(v)); p=c.text_frame.paragraphs[0]; ru=p.runs[0]; ru.font.size=Pt(sz); ru.font.name='Calibri'
            if j>0: p.alignment=PP_ALIGN.CENTER
            c.fill.solid()
            if i==0: c.fill.fore_color.rgb=head; ru.font.color.rgb=WHITE; ru.font.bold=True
            else:
                c.fill.fore_color.rgb=colr or (LG if i%2==0 else WHITE); ru.font.color.rgb=NAVY if j==0 else GREY
                if j==0: ru.font.bold=True
                if colr: ru.font.color.rgb=WHITE; ru.font.bold=True
    return t
def flow(s,x,y,w,h,steps,cols=None,sz=11):
    n=len(steps); sw=w/n
    for i,t in enumerate(steps):
        sh=box(s,x+i*sw,y,sw+0.12 if i<n-1 else sw,h,(cols or PAL)[i%6],shape=M.CHEVRON if i else M.PENTAGON); label(sh,t,sz)
def spectrum(s,x,y,w,items,rowh=0.55,lo='1 Very dovish',hi='5 Very hawkish'):
    """items: list of (name, [(score,filled,color)])"""
    n=len(items)
    for i,(nm,pts) in enumerate(items):
        yy=y+i*rowh
        txt(s,x,yy,1.9,rowh,nm,11,True,NAVY,anchor=MSO_ANCHOR.MIDDLE)
        tr=box(s,x+2.0,yy+rowh/2-0.04,w-2.0,0.08,MG,shape=M.RECTANGLE)
        for sc,fl,col in pts:
            cx=x+2.0+(sc-1)/4*(w-2.0)-0.13
            o=box(s,cx-0.04,yy+rowh/2-0.17,0.34,0.34,col if fl else WHITE,col,shape=M.OVAL)
            label(o,f'{sc:.1f}',8.5,True,WHITE if fl else col,PP_ALIGN.CENTER,False); o.text_frame.margin_left=o.text_frame.margin_right=0
        if len(pts)==2:
            a,b=pts[0][0],pts[1][0]
    gx=x+2.0
    for k in range(1,6):
        txt(s,gx+(k-1)/4*(w-2.0)-0.15,y+n*rowh,0.3,0.25,str(k),10,True,GREY,PP_ALIGN.CENTER)
    txt(s,gx-0.2,y+n*rowh+0.2,2,0.25,lo,9,False,BLUE); txt(s,gx+w-2.0-1.6,y+n*rowh+0.2,1.7,0.25,hi,9,False,RED,PP_ALIGN.RIGHT)
mo=lambda idx:[d.strftime('%b-%y') for d in idx]
rd=lambda f:pd.read_csv(S+f,index_col=0,parse_dates=True)
fixd=lambda d:d.index.where(d.index<'2026-12-31',pd.Timestamp('2026-12-17'))
ix=rd('indices_rebased_monthend.csv'); ix.index=fixd(ix)
ai=rd('aistocks_monthend.csv'); ai.index=fixd(ai); ai0=ai.copy(); ai=ai.drop(columns=['SNDK US Equity']); ai=(ai/ai.iloc[0]*100).round(0)
y=rd('yields_monthend.csv'); y.index=fixd(y)
fx=pd.read_csv(S+'fx_daily.csv',index_col=0,parse_dates=True); fm=fx.resample('ME').last(); fm.index=fixd(fm)
L=[json.loads(l) for l in open('/home/claude/data/iod_data/liquidity/parsed/mmo.jsonl')]
dfl=pd.DataFrame({'d':[pd.to_datetime(x['as_on']) for x in L],'v':[-x['net_liquidity_injected']/1e5 for x in L]}).set_index('d').resample('W').last().dropna()
a=pd.read_csv(S+'nsdl_fpi_auc_totals.csv')
cdw=openpyxl.load_workbook('/home/claude/out/Macro_Deck_Chart_Data.xlsx',data_only=True)['7_Credit_deposit']
cdr=[(c[0].value,c[3].value,c[4].value) for c in cdw.iter_rows(min_row=29) if c[3].value is not None][::2]
Q8P=['Q3 FY25','Q4 FY25','Q1 FY26','Q2 FY26','Q3 FY26','Q4 FY26','Q1 FY27','Q2 FY27']
Q8=['Q3 FY25\nOct-Dec 24','Q4 FY25\nJan-Mar 25','Q1 FY26\nApr-Jun 25','Q2 FY26\nJul-Sep 25','Q3 FY26\nOct-Dec 25','Q4 FY26\nJan-Mar 26','Q1 FY27\nApr-Jun 26','Q2 FY27\nJul-Sep 26']
# ---------- 1 title
s=P.slides.add_slide(BL); NUM[0]+=1
bg=box(s,0,0,13.333,7.5,NAVY,shape=M.RECTANGLE); box(s,0.8,3.55,2.2,0.05,GOLD,shape=M.RECTANGLE)
txt(s,0.8,1.6,11.5,1.8,'MacroEconomic & Markets Overview',40,True,WHITE)
txt(s,0.8,3.8,11,2.2,['Presentation to …….','','By ','','…….'],18,False,MG)
txt(s,0.8,6.3,11,0.4,'December 2026   |   19 Dec 2026',13,False,GOLD)
for i,(sy,cc) in enumerate([('$',BLUE),('€',TEAL),('¥',RUST),('₹',GOLD)]): icon(s,9.4+i*0.85,5.9,sy,cc,0.65,22)
trans(s,'wipe')
# ---------- 2 storyline
s=slide(0,'The story in one page: an energy shock lifted inflation, central banks hiked, and capital and liquidity moved','Eight links in one chain. Each slide picks up where the last one stops.','Synthesis of the data on the slides that follow.',tr='push')
steps=['Oil shock','Inflation jump','Fed, RBI hike','AI trade cracks','FPIs return','Yields reset','Rupee, forwards','Outlook']
for i,t in enumerate(steps):
    sw=12.33/8; x0=0.5+i*sw
    flow_col=PAL[i%6]
    sh=box(s,x0,2.0,sw+0.08 if i<7 else sw,1.0,flow_col,shape=M.CHEVRON if i else M.PENTAGON); label(sh,t,9,True,WHITE,PP_ALIGN.CENTER,False)
facts=[('+41%','Brent; peak $138 in April'),('6.2%','India CPI, from 0.5% a year ago'),('4.25% / 6.00%','Fed upper bound / RBI repo'),('-30%','SOX from 22 Jun peak'),('Rs 1.55L cr','record FPI inflow, Nov'),('4.99% / 7.25%','US / India 10Y yield'),('92.3','USD/INR; 6M premium 4.7%'),('20% vs 17%','credit vs deposit growth')]
for i,(v,l) in enumerate(facts):
    sw=12.33/8; kpi(s,0.5+i*sw+0.03,3.25,sw-0.08,1.15,v,l,PAL[i%6])
bul(s,0.5,4.6,6.05,1.75,'Outline',['Macro: four economies and the oil shock (slides 3-9)','Fed and RBI: policy, members, outlook (10-17)','Equities: the AI trade and India (18-23)','Bonds: US and India yields (24-25)','Rupee and liquidity: swaps, forwards, credit (26-29)','Outlook and projections (30)'],NAVY,10.5,'#')
bul(s,6.78,4.6,6.05,1.7,'The thread that links them',['Oil lifts prices; hikes follow','Higher US yields and the AI trade pulled money from India','Costly forwards and tight liquidity now shape credit'],RUST,11.5,'!')
# ---------- 3 GDP size vs growth (animated)
s=slide(0,'India is the fastest-growing of the four, but only an eighth of the US economy; the euro area is more than 4x India','Left: the three-year move in size and growth. Right: the latest common quarter (Q2 FY27, Jul-Sep 2026, y/y).','IMF WEO (nominal GDP, growth); World Bank (euro area GDP 2024-25, $16.6tn and $18.0tn; 2026 held at 2025 level); BEA (US y/y computed from quarterly rates), Eurostat, NBS, MoSPI for Q2 FY27.','Growth gap is widest in India (7.9%) vs US (2.4%) and euro area (1.3%): the next slide shows what the oil shock did to prices.')
PX,PY,PW,PH=1.25,2.15,5.6,3.45; XM,YM=36000,9.0
for gv in (0,3,6,9):
    yy=PY+PH-gv/YM*PH; box(s,PX,yy-0.005,PW,0.01,MG,shape=M.RECTANGLE); txt(s,PX-0.55,yy-0.13,0.5,0.26,f'{gv}%',9.5,False,GREY,PP_ALIGN.RIGHT)
for xv in (0,10000,20000,30000):
    xx=PX+xv/XM*PW; txt(s,xx-0.4,PY+PH+0.03,0.8,0.26,f'{xv//1000}tn' if xv else '0',9.5,False,GREY,PP_ALIGN.CENTER)
txt(s,PX,PY+PH+0.27,PW,0.26,'Nominal GDP ($ trillion)',10,True,NAVY,PP_ALIGN.CENTER); txt(s,0.5,1.85,3,0.28,'Real GDP growth (%)',10,True,NAVY)
YRS=[2024,2025,2026]
SZ={'US':[29185,30507,32642],'China':[18744,19398,21546],'Euro area':[16601,18010,18010],'India':[3909,4187,4060]}
GR={'US':[2.8,2.1,2.3],'China':[5.0,5.0,4.5],'Euro area':[0.9,1.5,1.1],'India':[6.5,7.6,7.0]}
CLR={'US':NAVY,'China':RUST,'Euro area':TEAL,'India':BLUE}
def pos(n,k):
    d=0.0078*SZ[n][k]**0.5; cx=PX+SZ[n][k]/XM*PW; cy=PY+PH-GR[n][k]/YM*PH; return cx,cy,d
from pptx.enum.dml import MSO_LINE
from pptx.enum.shapes import MSO_CONNECTOR
BUB={}
for n in SZ:
    cx,cy,d=pos(n,0); o=box(s,cx-d/2,cy-d/2,d,d,CLR[n],shape=M.OVAL)
    sf=o.fill._xPr.find('.//{http://schemas.openxmlformats.org/drawingml/2006/main}srgbClr'); al=etree.SubElement(sf,'{http://schemas.openxmlformats.org/drawingml/2006/main}alpha'); al.set('val','80000'); BUB[n]=o
for i,n in enumerate(SZ):
    xx=PX+0.1+i*1.35; box(s,xx,PY+PH+0.62,0.16,0.16,CLR[n],shape=M.OVAL); txt(s,xx+0.2,PY+PH+0.55,1.1,0.3,n,10.5,True,CLR[n])
YL={}
for k,yv in enumerate(YRS):
    t=txt(s,PX+PW-3.9,PY+0.02,3.85,1.05,[str(yv),'GDP $tn: '+' | '.join(f'{n.replace("Euro area","Euro")} {SZ[n][k]/1000:.1f}' for n in SZ)],34,True,NAVY,PP_ALIGN.RIGHT); t.fill.solid(); t.fill.fore_color.rgb=WHITE; YL[k]=t
    r2=t.text_frame.paragraphs[1].runs[0]; r2.font.size=Pt(9.5); r2.font.bold=False; r2.font.color.rgb=GREY
txt(s,PX,PY+PH+0.88,PW,0.3,'Bubble area = nominal GDP; each bubble grows or shrinks with GDP as the years change.',9,False,GREY)
GDP_ANIM={'bub':BUB,'pos':pos,'yl':YL,'names':list(SZ)}
CQ=chart(s,T.COLUMN_CLUSTERED,['US','Euro area','China','India'],{'Real GDP, % y/y, Q2 FY27':[2.4,1.3,4.5,7.9]},7.2,1.85,3.3,4.45,'Latest common quarter: Q2 FY27, % y/y',lbl=True,cols=[NAVY])
kpi(s,10.65,1.9,2.18,0.95,'$32.6tn','US, 2026 nominal',NAVY,'$'); kpi(s,10.65,2.95,2.18,0.95,'$21.5tn','China',RUST,'¥'); kpi(s,10.65,4.0,2.18,0.95,'$18.0tn','Euro area (2025)',TEAL,'€'); kpi(s,10.65,5.05,2.18,0.95,'$4.1tn','India, growth 7.0%',BLUE,'₹')
# ---------- 4 oil -> inflation
s=slide(0,'The oil shock hit prices unevenly: India and the euro area saw the biggest jumps, China almost none at consumer level','Left: Brent path in 2026. Right: headline consumer inflation, November 2025 vs November 2026.','Brent: market prices (Reuters, Bloomberg); CPI: BLS, Eurostat, NBS, MoSPI (Nov-25 from official releases); China PPI: NBS.','Higher prices forced central banks to act: the Fed first, then the RBI.')
chart(s,T.LINE,['1 Jan','27 Feb','7 Apr','early Jul','Oct','16 Dec'],{'Brent ($/bbl)':[61,71,138,70,135,86]},0.5,1.85,5.2,3.4,'Brent crude, 2026 ($/bbl)',fmt='0',lbl=True,cols=[RUST])
chart(s,T.COLUMN_CLUSTERED,['US','Euro area','China','India'],{'Nov 2025':[2.7,2.2,0.7,0.5],'Nov 2026':[3.7,3.7,0.6,6.2]},5.9,1.85,6.9,3.4,'Headline CPI inflation, % y/y',lbl=True,cols=[MG,RED])
kpi(s,0.5,5.4,2.95,0.9,'+41%','Brent, 2026 year to date',RUST,'!'); kpi(s,3.55,5.4,2.95,0.9,'$138','peak on 7 April',GOLD,'$'); kpi(s,6.6,5.4,3.1,0.9,'PPI +5.3%','China factory-gate prices, Nov',TEAL,'¥'); kpi(s,9.8,5.4,3.03,0.9,'+5.7pp','India CPI change in a year',BLUE,'₹')
# ---------- 5 US
s=slide(0,'US: growth re-accelerated to 4.3% in Q2 FY27, but inflation of 3.7% and a stalling labour market (payrolls -6k) leave the Fed little room','Left: real GDP growth, eight quarters, Indian FY (Q2 FY27 = US Q3 2026), q/q annualised. Right: supports and strains.','BEA (GDP, 2nd estimate 25 Nov 2026); BLS (CPI, payrolls); BEA (PCE).','With inflation above 3.5% and growth strong, the Fed chose to hike: see the Fed section.')
chart(s,T.COLUMN_CLUSTERED,Q8,{'US real GDP, % q/q annualised':[2.4,0.1,3.8,4.4,0.5,2.5,2.2,4.3]},0.5,1.85,6.7,3.2,'US real GDP growth, % q/q annualised',lbl=True,cols=[BLUE])
kpi(s,0.5,5.2,1.55,1.1,'3.7%','CPI, Nov',RED,'%'); kpi(s,2.1,5.2,1.55,1.1,'3.8%','PCE, Oct',RUST,'%'); kpi(s,3.7,5.2,1.7,1.1,'-6k','payrolls, Nov',RED,'-'); kpi(s,5.45,5.2,1.75,1.1,'4.0%','unemployment',GOLD,'U')
bul(s,7.4,1.85,5.43,2.1,'Supports',['Q2 FY27 GDP +4.3% annualised; y/y about +2.4%','AI-related investment and services demand','Equities near highs: S&P 500 +22% in two years'],GREEN,11.5,'+')
bul(s,7.4,4.05,5.43,2.25,'Strains',['Inflation well above 2%; PCE 3.8%','Payrolls -6k in Nov, unemployment 4.0%: hiring has stalled','Composite PMI 51.3 (Dec flash), down from 58.4 in Sep','10-year yield 4.99%, 30-year 5.37%'],RED,11.5,'-')
# ---------- 6 EZ
s=slide(0,'Euro area: slow growth (+0.4% q/q), energy-led inflation of 3.7%, a third ECB hike to 2.75% and France as the fiscal weak spot','Top: growth (Indian FY quarters: Q2 FY27 = Jul-Sep 2026), what drives inflation, and the France-Germany spread. Below: the dashboard.','Eurostat (GDP 7 Dec, HICP flash Nov); S&P Global flash PMI (16 Dec); ECB; Reuters poll (9 Dec); OECD Dec 2026; CNBC and Admiral Markets for France.','Euro area and US face the same oil shock; China does not: next, China.')
chart(s,T.LINE,Q8P,{'Euro area real GDP, % q/q':[0.3,0.5,0.0,0.3,0.2,0.0,0.6,0.4]},0.5,1.85,4.1,2.85,'Real GDP growth, % q/q',lbl=True,cols=[TEAL])
chart(s,T.COLUMN_CLUSTERED,['Energy','Services','Food, alcohol, tobacco','Non-energy goods'],{'HICP, % y/y (Nov)':[18.1,3.1,1.7,1.1]},4.7,1.85,4.1,2.85,'HICP components, Nov 2026, % y/y',lbl=True,cols=[RUST],ymin=0)
chart(s,T.LINE,['Jan','23 Oct','6 Nov','Early Dec'],{'France-Germany 10Y spread (bp)':[56,176,154,125]},8.9,1.85,3.93,2.85,'France-Germany 10Y spread (bp)',lbl=True,fmt='0',cols=[PURP],ymin=0)
for i,(v,l,c_,sy) in enumerate([('3.7% / 2.4%','HICP / core, Nov',RED,'%'),('6.6%','unemployment, Oct',GOLD,'U'),('51.3','composite PMI, Dec flash (services 50.9, mfg 52.1)',BLUE,'#'),('2.75%','ECB deposit after 17 Dec hike; one more expected by mid-2027',TEAL,'€'),('5.4% / 119%','France deficit 2026 / debt',PURP,'!'),('1.0 / 1.1%','OECD growth 2026 / 2027',GREEN,'+')]):
    kpi(s,0.5+(i%3)*4.14,4.85+(i//3)*0.78,4.0,0.72,v,l,c_,sy)
# ---------- 7 China
s=slide(0,'China: exports and chips hold growth near 4.5%, but the housing slump, weak consumption and 17% youth joblessness keep domestic demand soft','Left to right: growth (Q2 FY27 = Jul-Sep 2026), producer-consumer prices, youth unemployment (16-24). Below: structural drags.','NBS (GDP Q2 FY27, CPI/PPI Nov 2026, youth unemployment Jun-Oct 2026); customs data via press reports; IMF.','China exports disinflation to the world while India and the US import oil inflation; now the home economy: India.')
chart(s,T.LINE,Q8P,{'China real GDP, % y/y':[5.4,5.4,5.2,4.8,4.5,5.0,4.3,4.5]},0.5,1.85,4.3,2.85,'Real GDP growth, % y/y',lbl=True,cols=[RUST],ymin=0)
chart(s,T.COLUMN_CLUSTERED,['PPI Oct','PPI Nov','CPI Oct','CPI Nov','Core CPI Nov'],{'% y/y':[5.7,5.3,0.7,0.6,0.8]},4.9,1.85,4.0,2.85,'Producer vs consumer prices, % y/y',lbl=True,cols=[TEAL],ymin=0)
chart(s,T.COLUMN_CLUSTERED,['Jun','Jul','Aug','Sep','Oct'],{'Youth unemployment, %':[14.9,17.9,18.9,18.0,17.2]},9.0,1.85,3.83,2.85,'Youth unemployment (16-24), %',lbl=True,cols=[PURP],ymin=0)
for i,(v,l,c_,sy) in enumerate([('-20.6%','property investment, Jan-Sep (housing slump)',RED,'-'),('-7.2%','fixed-asset investment, Jan-Sep',RED,'-'),('Weak','consumption; IMF urges fiscal support',GOLD,'!'),('17.2%','youth unemployment, Oct (18.9% Aug peak)',PURP,'U'),('$938bn','trade surplus Jan-Sep; net exports 39% of Q2 FY27 growth',GREEN,'$'),('-21%','CSI 300 from 22 Jun peak',RUST,'v')]):
    kpi(s,0.5+(i%3)*4.14,4.85+(i//3)*0.78,4.0,0.72,v,l,c_,sy)
# ---------- 8 India
s=slide(0,'India: growth is steady near 8% and credit is surging, but inflation at 6.2% has pushed it out of the RBI band','Left: GDP growth y/y by Indian fiscal quarter (new 2022-23 base series). Right: strengths and strains.','MoSPI (new base series, quarterly GDP to Q2 FY27); MoSPI CPI; RBI credit data; Bloomberg (Nifty).','Inflation above 6% explains the RBI turn: the RBI section follows the Fed.')
chart(s,T.COLUMN_CLUSTERED,['Q3 FY25\nOct-Dec 24','Q4 FY25\nJan-Mar 25','Q1 FY26\nApr-Jun 25','Q2 FY26\nJul-Sep 25','Q3 FY26\nOct-Dec 25','Q4 FY26\nJan-Mar 26','Q1 FY27\nApr-Jun 26','Q2 FY27\nJul-Sep 26'],{'India real GDP, % y/y':[7.4,6.6,6.9,8.1,7.7,8.6,7.8,7.9]},0.5,1.85,6.7,3.2,'India real GDP growth, % y/y (fiscal quarters)',lbl=True,cols=[GOLD],ymin=0)
kpi(s,0.5,5.2,1.6,1.1,'6.2%','CPI, Nov',RED,'%'); kpi(s,2.15,5.2,1.6,1.1,'9.0%','food inflation',RUST,'!'); kpi(s,3.8,5.2,1.6,1.1,'20.1%','bank credit y/y',GREEN,'₹'); kpi(s,5.45,5.2,1.75,1.1,'$49.6bn','trade deficit, Nov',GOLD,'$')
bul(s,7.4,1.85,5.43,2.1,'Supports',['Q2 FY27 growth 7.9% y/y, FY27 RBI projection 7.5%','Q2 FY27 corporate earnings +27%','Credit growth 20%, highest in years','Composite PMI 56.3 (Nov flash): strongest of the four'],GREEN,11.5,'+')
bul(s,7.4,4.05,5.43,2.25,'Strains',['CPI 6.1-6.2% (Oct-Nov), above the 6% limit','Core CPI 4.5% (Oct); wide trade deficit with oil near $86','Rupee fell to 96.8 in May; 92.3 now'],RED,11.5,'-')
# ---------- 9 scorecard
s=slide(0,'Scorecard: India grows fastest and has the highest inflation and the highest policy rate; China is the mirror image','Four economies on the same six measures; colour shows relative position (green strongest, red weakest).','As per earlier slides; policy rates: Fed upper bound, ECB deposit, PBOC not shown, RBI repo; 2-year equity return from Bloomberg (31 Dec 24 to 17 Dec 26).','The scorecard shows two economies with hawkish central banks: US and India. First the Fed.')
G=(GREEN);Rr=(RED);Y=GOLD
rows=[['Measure','United States','Euro area','China','India'],
['Real GDP, Q2 FY27 y/y',('2.4%',Y),('1.3%',Rr),('4.5%',G),('7.9%',G)],
['Headline inflation, Nov 2026',('3.7%',Rr),('3.7%',Rr),('0.6%',G),('6.2%',Rr)],
['Policy rate',('4.25% (upper)',Y),('2.75% (hiked 17 Dec)',G),('n/a',GREY),('6.00%',Rr)],
['10-year government yield',('4.99%',Rr),('3.1%*',G),('n/a',GREY),('7.25%',Rr)],
['Equity index, 2-year return',('+22% (S&P 500)',G),('+25% (Stoxx 600)',G),('+1.5% (CSI 300)',Rr),('+8.5% (Nifty 50)',Y)],
['Unemployment',('4.0% (Nov)',Y),('6.6% (Oct)',Rr),('n/a',GREY),('4.9% (Oct)',G)],
['Composite PMI',('51.3 (Dec flash)',Y),('51.3 (Dec flash)',Y),('n/a',GREY),('56.3 (Nov flash)',G)],
['Main drivers',('AI capex; sticky inflation',BLUE),('Energy; weak France',BLUE),('Exports; weak property',BLUE),('Domestic demand; oil',BLUE)]]
table(s,0.5,1.9,12.33,rows,[3.0,2.28,2.7,2.0,2.35],11,0.45)
txt(s,0.5,6.1,12,0.3,'*German 10-year yield, 16 Dec; PMI, unemployment and 10Y as of 16-17 Dec. China policy and bond data not collected. Colours are the presenter\'s relative ranking, not an official metric.',9.5,False,GREY)
# ---------- 10 Fed path
s=slide(1,'The Fed has hiked twice since September; the dot plot points to two more hikes in 2027','Left: fed funds upper bound, Jul-Dec 2026. Right: the median dot for each year (SEP, 9 Dec 2026) and what each meeting delivered.','FOMC statements and Summary of Economic Projections, 9 Dec 2026. Chair Warsh gives no forward guidance and submits no dot.','The path is clear; who inside the committee is pushing it, is next.',tr='push')
chart(s,T.LINE,['Jul','Aug','Sep','Oct','Nov','Dec'],{'Fed funds, upper bound (%)':[3.75,3.75,4.00,4.00,4.00,4.25]},0.5,1.85,5.6,3.0,'Fed funds target, upper bound (%)',fmt='0.00',ymin=3.5,ymax=4.5,cols=[BLUE])
chart(s,T.LINE,['2026','2027','2028','2029','Longer run'],{'Median dot (%)':[4.1,4.6,4.1,3.6,3.4]},6.2,1.85,6.63,3.0,'Median fed funds projection by year-end (%)',lbl=True,fmt='0.0',cols=[NAVY],ymin=0)
rows=[['Meeting','Decision','Vote','Context'],['28-29 Jul','Hold 3.50-3.75','9-3','Hammack, Kashkari, Logan wanted a hike'],['16 Sep','+25bp to 3.75-4.00','Unanimous','First hike in 3+ years'],['28 Oct','Hold','10-2','Cook, Hammack dissent for hike'],['9 Dec','+25bp to 4.00-4.25','12-0','"Remove a second dose of accommodation"']]
table(s,0.5,4.95,12.33,rows,[1.6,2.6,1.6,6.53],10.5,0.28)
# ---------- 11 Fed members
s=slide(1,'Inside the committee: hawks (Hammack, Logan, Kashkari) set the pace and even doves now back hikes','Analyst view on a 1 (very dovish) to 5 (very hawkish) scale, based on votes, dissents and public remarks. Not an official measure.','FOMC votes and dissents; member speeches (Waller, Warsh, others); analyst assessment.','Hawkish voters plus sticky inflation mean markets price more hikes: see the next slide.')
spectrum(s,0.5,1.95,7.4,[('Hammack',[(5,True,RED)]),('Logan',[(4.5,True,RED)]),('Kashkari',[(4.5,True,RED)]),('Cook',[(4,True,RUST)]),('Waller',[(4,True,RUST)]),('Warsh (Chair)',[(3.5,True,GOLD)])],0.6)
bul(s,8.2,1.85,4.63,4.4,'Evidence behind the scores',['Hammack: dissented for hikes in Jul and Oct','Logan, Kashkari: dissented for a hike in Jul','Cook: moved hawkish in Oct, first governor dissent alongside a bank president since 1992','Waller: voted to hike; 2-3 more hikes in 2027; cut only late 2027','Warsh: no forward guidance, no dot, data-led','Other members not scored'],NAVY,11.5,'#')
# ---------- 12 Fed outlook
s=slide(1,'Next six months: markets price a January hike and one or two more in 2027; the data to watch is inflation and payrolls','Left: market-implied odds. Right: calendar and the swing factors.','Kalshi; CME FedWatch (7 Dec 2026); FOMC calendar; Waller remarks. Odds change daily.','What the Fed does matters for India: the RBI faces the same inflation problem. Next, the RBI.')
chart(s,T.COLUMN_CLUSTERED,['Hike on 27 Jan','50bp+ more by Nov 2027','3+ hikes in 2027'],{'Probability (%)':[75,76.5,42.4]},0.5,1.85,5.8,3.4,'Market-implied probabilities (%)',fmt='0',lbl=True,cols=[BLUE],ymin=0,ymax=100)
flow(s,6.5,1.95,6.33,0.9,['Jan 26-27 FOMC','Feb-Jun data','Fewer meetings in 2027 (7)'],[BLUE,TEAL,PURP],11)
bul(s,6.5,3.0,3.1,2.3,'Hawkish risks',['CPI stays above 3.5%','Oil rebound above $100','Hawks lead the dots'],RED,11,'^'); bul(s,9.73,3.0,3.1,2.3,'Dovish risks',['Payrolls stay negative','Equities fall further','Oil keeps easing from $86'],GREEN,11,'v')
kpi(s,0.5,5.4,2.95,0.9,'~75%','Jan hike (70-80% range)',BLUE,'%'); kpi(s,3.55,5.4,2.75,0.9,'4.50-4.75%','CME-implied Nov-27 range',TEAL,'$'); kpi(s,6.5,5.4,6.33,0.9,'Late 2027','Earliest cut in Waller\'s base case',GOLD,'?')
# ---------- 13 RBI path
s=slide(2,'The RBI reversed 125bp of easing with 75bp of hikes in two meetings after inflation broke the 6% band','Left: repo rate. Right: RBI projections for CPI and why the Committee moved.','RBI MPC statements (7 Oct, 4 Dec 2026); MoSPI.','Who on the MPC pushed for what, is next.',tr='push')
chart(s,T.LINE,['Jul','Aug','Sep','Oct','Nov','Dec'],{'RBI repo rate (%)':[5.25,5.25,5.25,5.5,5.5,6.0]},0.5,1.85,5.2,3.0,'RBI repo rate (%)',fmt='0.00',ymin=5,ymax=6.25,cols=[RUST])
chart(s,T.LINE,['FY27','Q3 FY27','Q4 FY27','Q1 FY28','Q2 FY28'],{'RBI CPI projection (%)':[5.3,6.3,6.1,5.8,5.3]},5.85,1.85,6.98,3.0,'RBI CPI projection, % y/y (4 Dec 2026)',lbl=True,cols=[PURP],ymin=0)
flow(s,0.5,5.0,12.33,0.7,['Aug: hold 5.25%, neutral','7 Oct: +25bp to 5.50%, stance tightened','4 Dec: +50bp to 6.00% (5-1)','SDF 5.75%, MSF 6.25%'],[TEAL,BLUE,RUST,NAVY],11)
kpi(s,0.5,5.85,4.0,0.5,'CPI 6.1% in Oct, first breach of 6% in two years','',RED); kpi(s,4.6,5.85,4.2,0.5,'GDP FY27 projection 7.5%','',GREEN); kpi(s,8.9,5.85,3.93,0.5,'Over half of CPI basket above 4%','',GOLD)
# ---------- 14 MPC
s=slide(2,'Analyst view of the MPC: four of six members lean hawkish; Kumar and Singh remain the doves','Hollow dot = June 2026, filled dot = August 2026 (1 very dovish to 5 very hawkish). Oct and Dec minutes to be re-scored.','Analyst sentiment note on MPC minutes (Jun and Aug 2026); original -5..+5 scale (+ dovish) converted: 3 - 0.4 x score. Oct/Dec dissents per MPC records.','The Governor\'s own stance matters most; see how it has shifted since August.')
f=lambda v:round(3-0.4*v,1)
mem=[('Malhotra (Governor)',-0.5,-0.5),('S. Bhattacharya',-1.5,-2.0),('I. Bhattacharyya',0.0,-0.5),('P. Gupta',2.0,-1.0),('R. Singh',2.5,1.0),('N. Kumar',1.5,1.5)]
spectrum(s,0.5,1.95,7.6,[(n,[(f(j),False,BLUE),(f(a),True,NAVY)]) for n,j,a in mem],0.6)
kpi(s,8.4,1.95,2.2,1.0,'2.7','committee average, June',BLUE,'J'); kpi(s,10.65,1.95,2.18,1.0,'3.1','committee average, August',NAVY,'A')
bul(s,8.4,3.1,4.43,3.15,'What the votes since then show',['7 Oct: 6-0 for +25bp; Kumar and Singh dissented on the stance change','4 Dec: 5-1 on size; Kumar wanted +25bp, not +50bp','Gupta shifted most (2.2 to 3.4) between June and August','Doves have accepted the need to hike but prefer smaller steps'],NAVY,11.5,'#')
# ---------- 15 Governor
s=slide(2,'The Governor moved from a neutral hold in August to a clearly hawkish stance by December','Timeline of the Governor\'s messaging, Aug-Dec 2026.','RBI MPC minutes (Aug, Oct 2026), Dec policy statement.','The Governor says the size and duration of the cycle depend on data: so what is next for the RBI?')
nodes=[('Aug','Hold at 5.25%, neutral. Hawkishness score 3.2 of 5 (1 = very dovish, 5 = very hawkish).',TEAL),('7 Oct','+25bp; stance to calibrated tightening. Minutes (21 Oct): cuts "off the table"; signs of generalised inflation.',BLUE),('Oct minutes','37% of CPI items above 4% in Aug vs 20% in March; further hike "might be needed".',PURP),('4 Dec','+50bp to 6.00%: act decisively to anchor expectations.',RUST)]
ln=box(s,0.9,2.65,11.6,0.06,MG,shape=M.RECTANGLE)
txt(s,0.5,6.45,12.3,0.45,'Hawkishness score: analyst reading of MPC minutes and statements, 1 (very dovish) to 5 (very hawkish), 3 = neutral. Not an RBI measure; to be revised after the December minutes.',10,False,GREY)
for i,(d,t,cc) in enumerate(nodes):
    x=0.6+i*3.1; o=box(s,x+1.1,2.45,0.45,0.45,cc,shape=M.OVAL); label(o,str(i+1),12)
    txt(s,x,1.9,2.7,0.45,d,14,True,cc,PP_ALIGN.CENTER); b=box(s,x,3.05,2.85,1.9,LG); txt(s,x+0.1,3.12,2.65,1.75,t,12.5,False,GREY)
kpi(s,0.5,5.15,3.9,1.1,'37%','CPI items above 4% (Aug) vs 20% in March',RED,'%'); kpi(s,4.55,5.15,3.9,1.1,'+75bp','Oct and Dec hikes combined',RUST,'+'); kpi(s,8.6,5.15,4.23,1.1,'Data-led','Governor on size and length of cycle',BLUE,'?')
# ---------- 16 RBI outlook
s=slide(2,'Next six months: another 25 to 50bp of RBI tightening is expected, then a long hold; the repo-CPI gap decides it','Left: policy repo vs RBI inflation projection. Right: meetings and drivers.','RBI projections (4 Dec 2026); MPC calendar; expected 25-50bp of further hikes is a analyst view, not an RBI forecast.','Wholesale prices and the breadth of price rises set the risks to that path: next.')
chart(s,T.LINE,['Dec-26','Q4 FY27 (Jan-Mar)','Q1 FY28 (Apr-Jun)','Q2 FY28 (Jul-Sep)'],{'Repo, +25bp scenario':[6.00,6.25,6.25,6.25],'Repo, +50bp scenario':[6.00,6.50,6.50,6.50],'RBI CPI projection (%)':[6.3,6.1,5.8,5.3]},0.5,1.85,6.2,3.5,'Repo scenarios vs RBI CPI projection (%)',fmt='0.00',cols=[RUST,GOLD,PURP],ymin=4,ymax=7)
flow(s,6.9,1.95,5.93,0.8,['3-5 Feb MPC','Apr MPC','Jun MPC'],[BLUE,TEAL,PURP],12)
bul(s,6.9,2.9,5.93,2.45,'Drivers',['Real policy rate: repo 6.00 less CPI 6.2 is about zero, so room remains','CPI projected above 5.5% till Q1 FY28','Oil and rupee: RBI keeps conditions orderly and curbs excessive volatility','Credit growth at 20% vs deposits at 17%','Upside risks to inflation: wholesale prices and breadth of price rises'],NAVY,11.5,'#')
kpi(s,0.5,5.5,4.0,0.8,'+25 to 50bp','Expected further hikes, next 6 months',RUST,'!'); kpi(s,4.6,5.5,4.0,0.8,'No cuts before late 2027','Governor: cuts are off the table',BLUE,'x'); kpi(s,8.7,5.5,4.13,0.8,'GDP 7.5% FY27','RBI projection',GREEN,'+')
# ---------- 17 inflation risks
s=slide(2,'India\'s inflation risks are building: wholesale prices are 5.8 points above retail and price rises are broadening','Left: wholesale (WPI) inflation. Middle: share of CPI items rising faster than 6% a year. Right: what it means for the RBI.','OEA WPI (2022-23=100), MoSPI CPI (2024=100 item indices and weights), PricePulse India. Chart values read from PricePulse India charts, approximate.','Policy tightening has coincided with a strong AI-led equity cycle: see how global equities behaved.')
MM=['Dec','Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov']
chart(s,T.LINE,MM,{'WPI inflation, % y/y':[0.3,1.2,2.2,4.0,8.4,9.9,10.0,9.8,9.9,11.4,12.3,11.9]},0.5,1.85,4.3,3.5,'Wholesale inflation, % y/y (Dec 2025 to Nov 2026)',fmt='0',cols=[RUST],ymin=0,legend=False)
chart(s,T.LINE,MM,{'Share of CPI items above 6%':[11.5,11.2,12.8,13.1,15.4,17.0,18.7,18.4,19.3,22.3,26.5,32.4]},4.9,1.85,4.3,3.5,'Share of CPI items above 6% a year (%), Dec 2025 to Nov 2026',fmt='0',cols=[BLUE],ymin=10,legend=False)
bul(s,9.3,1.85,3.53,3.5,'Risks to the RBI Path',['Cost pass-through: WPI at 11.9% vs CPI at 6.2% has yet to reach shelves','Breadth: 32% of CPI items above 6%, from 11% in December','Oil: Brent at $86 vs $61 in January; the IMF assumes Hormuz reopens only in March 2027','Rupee: a weaker rupee lifts import costs','RBI projects CPI at 5.8% in Q1 FY28: risks lean up'],RUST,10.5,'!')
kpi(s,0.5,5.5,3.0,0.8,'11.9%','WPI inflation, Nov',RUST,'%'); kpi(s,3.6,5.5,3.0,0.8,'+5.8pp','WPI minus CPI gap',NAVY,'+'); kpi(s,6.7,5.5,3.0,0.8,'32.4%','CPI items above 6%, Nov',BLUE,'#'); kpi(s,9.8,5.5,3.03,0.8,'6.2%','CPI, Nov (RBI band 4% +/- 2)',TEAL,'₹')
# ---------- 17 indices
s=slide(3,'Two years of AI-led gains: semiconductors doubled and US indices rose 22-30%, while India and China lagged','Month-end index levels rebased to 100 at 31 Dec 2024.','Bloomberg; last point 17 Dec 2026.','The leaders behind the semiconductor line are the AI winners: next, their numbers.',tr='push')
chart(s,T.LINE,mo(ix.index),{'S&P 500':ix.iloc[:,0].round(1),'Nasdaq 100':ix.iloc[:,1].round(1),'SOX (semiconductors)':ix.iloc[:,2].round(1),'Stoxx 600':ix.iloc[:,3].round(1),'CSI 300':ix.iloc[:,4].round(1),'Nifty 50':ix.iloc[:,5].round(1)},0.5,1.85,8.6,4.45,'Equity indices, 31 Dec 2024 = 100',fmt='0',cols=[NAVY,BLUE,RUST,TEAL,AMB,VIOL])
for i,(v,l,c_,sy) in enumerate([('+104%','SOX',RUST,'^'),('+30%','Nasdaq 100',BLUE,'^'),('+25%','Stoxx 600',TEAL,'^'),('+22%','S&P 500',NAVY,'^'),('+8.5%','Nifty 50',VIOL,'>'),('+1.5%','CSI 300',AMB,'>')]):
    kpi(s,9.3,1.88+i*0.74,3.53,0.68,v,l+' since Dec 2024',c_,sy)
# ---------- 18 AI winners
s=slide(3,'The AI trade: memory and power stocks rose 5 to 10 times, absorbing global equity flows','Left: rebased stock prices (31 Dec 2024 = 100, month-end). Right: the chain from AI demand to global flows.','Bloomberg; SanDisk (listed Feb 2025) from first available price.','A move this large pulled money away from every other market, India included. But it has since cracked.')
chart(s,T.LINE,mo(ai.index),{'GE Vernova':ai.iloc[:,0],'Micron':ai.iloc[:,1],'SK Hynix':ai.iloc[:,2],'Vistra':ai.iloc[:,3],'Constellation':ai.iloc[:,4],'Lumen':ai.iloc[:,5]},0.5,1.85,7.6,4.45,'AI winners, share price 31 Dec 2024 = 100',fmt='0',cols=[TEAL,RUST,GOLD,DT,LT,BLUE])
for i,(t,cc) in enumerate([('AI chip demand',NAVY),('Memory prices and earnings jump',RUST),('Power demand lifts utilities',TEAL),('Passive and active flows follow',BLUE)]):
    o=box(s,8.35,1.95+i*0.7,4.48,0.55,cc); label(o,t,12)
    if i<3: ar=box(s,10.4,2.5+i*0.7,0.3,0.15,GREY,shape=M.DOWN_ARROW)
kpi(s,8.35,4.8,2.15,0.75,'+922%','Micron',RUST,'^'); kpi(s,10.68,4.8,2.15,0.75,'+604%','SK Hynix',GOLD,'^'); kpi(s,8.35,5.6,2.15,0.7,'+2,046%','SanDisk (from Feb 25)',DR,'^'); kpi(s,10.68,5.6,2.15,0.7,'+145%','GE Vernova',TEAL,'^')
# ---------- 19 cracks
s=slide(3,'Since June the AI leaders have fallen 30-60% from their peaks, the first sign the trade is not one-way','Distance from the all-time high, as of 17 Dec 2026, with the date each peaked.','Bloomberg, 17 Dec 2026 vs highest close.','Money has started to look elsewhere. India, which lost most to AI, is where it is going.')
nm=['SanDisk','SK Hynix','CSI 300','SOX','Micron','GE Vernova','Nasdaq 100','S&P 500','Nifty 50']; dd=[-66.9,-58.6,-21.1,-30.4,-29.1,-31.5,-12.2,-8.0,-2.5]
chart(s,T.COLUMN_CLUSTERED,nm,{'Decline from peak (%)':dd},0.5,1.85,8.0,4.45,'Decline from peak close (%)',fmt='0.0',lbl=True,cols=[RUST])
rows=[['Peak date','Assets'],['22-25 Jun','SOX, Micron, SK Hynix, SanDisk, CSI 300'],['30 Jun','GE Vernova'],['6 Oct','S&P 500, Nasdaq 100'],['13 Nov','Stoxx 600'],['2 Jan','Nifty 50']]
table(s,8.7,1.95,4.13,rows,[1.2,2.93],10.5,0.42)
bul(s,8.7,4.6,4.13,1.7,'Reading it',['Chips and memory peaked first, indices followed','Nifty never made a new high after Jan'],NAVY,11,'#')
# ---------- 20 FPI
s=slide(4,'India lost foreign money to the AI trade: FPI equity holdings fell Rs 12 lakh cr to March, then rebuilt as AI cracked','Left: FPI equity assets under custody (NSDL). Right: net equity flows in the months collected.','NSDL (fpi.nsdl.in), AUC all categories (months available); press reports of monthly net equity flows. Dec-25 to Mar-26: -16%.','Valuation and earnings explain why the money came back: next.',tr='push')
chart(s,T.AREA,[pd.to_datetime(m).strftime('%b-%y') for m in a.month],{'FPI equity AUC (Rs lakh cr)':(a.equity_auc_cr/1e5).round(1)},0.5,1.85,6.3,3.6,'FPI equity assets under custody (Rs lakh cr)',fmt='0.0',lbl=True,cols=[BLUE],ymin=50)
chart(s,T.COLUMN_CLUSTERED,['Feb','Mar','Apr','May','Sep','Oct','Nov'],{'Net equity flow, Rs lakh cr':[0.23,-1.17,-0.61,-0.33,-0.36,-0.35,1.55]},6.95,1.85,5.88,3.6,'FPI net equity flows, 2026 (Rs lakh cr)',fmt='0.00',lbl=True,cols=[TEAL])
kpi(s,0.5,5.55,3.0,0.75,'-16%','AUC, Dec-25 to Mar-26',RED,'v'); kpi(s,3.6,5.55,3.0,0.75,'-Rs 1.17 lakh cr','Record outflow, Mar-26',RUST,'!'); kpi(s,6.7,5.55,3.0,0.75,'+Rs 1.55 lakh cr','Record inflow, Nov-26',GREEN,'^'); kpi(s,9.8,5.55,3.03,0.75,'-Rs 1.6 lakh cr','2025 outflow (record)',GOLD,'$')
# ---------- 21 AI vs rest
s=slide(4,'No Indian stock story could compete with AI winners returning 5 to 20 times in two years','Share-price change since 31 Dec 2024 (SanDisk since 13 Feb 2025), % return, by segment.','Bloomberg, to 17 Dec 2026. AI names are US/Korea-listed; Nifty 50 for India.','Capital followed the AI winners and left India behind. Valuations show how far India de-rated.')
names=['SanDisk (storage)','Micron (memory)','SK Hynix (memory)','GE Vernova (power equip.)','Constellation (nuclear)','Nifty 50 (India)','Vistra (power)','Lumen (network)']
vals=[2046,922,604,145,20,8.5,-2,-9]
chart(s,T.COLUMN_CLUSTERED,names,{'Return since Dec 2024 (%)':vals},0.5,1.85,8.3,4.45,'Share-price return since 31 Dec 2024 (%)',fmt='#,##0',lbl=True,cols=[BLUE])
bul(s,9.0,1.85,3.83,4.45,'Why India could not compete',['Memory and power earnings growth outpaced any Indian sector','Global funds had to own the winners or lag benchmarks','India offered 18-27% earnings growth, but no AI exposure','So FPIs sold India to fund AI positions'],NAVY,11.5,'?')
# ---------- 22 PE
PE={2024:[22.97,22.66,22.87,22.82,21.52,22.32,23.25,22.95,23.61,23.38,22.23,22.40],2025:[21.36,20.48,20.05,21.30,22.14,22.44,22.58,21.71,21.90,22.64,22.52,22.64],2026:[22.37,22.35,20.55,20.99,20.59,20.56,20.73,20.56,19.78,19.27,20.62,21.09]}
pe=[v for yr in PE for v in PE[yr]]; pel=[f'{m}-{str(yr)[2:]}' for yr in PE for m in ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec']]
s=slide(4,'Nifty valuations slid from 23.6x (Sep 2024) to a low of 19.3x in Oct 2026 while earnings grew; at 20.9x it now sits at its median','Top: Nifty 50 trailing PE, monthly median, Jan 2024 to Dec 2026. Below: the same data as a heatmap (green cheaper, rust richer).','nifty-pe-ratio.com (monthly median PE heatmap, export 18 Dec 2026; Dec-26 = month to date; current 20.90, median 20.86, PB 3.15); company results; NSDL.','Cheaper valuations plus strong earnings brought FPIs back. Now the bond market, where the story is different.')
chart(s,T.LINE,pel,{'Nifty 50 PE, monthly median (x)':pe},0.5,1.85,8.2,2.55,'Nifty 50 trailing PE, monthly median (x)',fmt='0',cols=[RUST],ymin=17,ymax=25,legend=False)
hm=[['Year']+['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec']]
for yr in PE:
    row=[str(yr)]
    for v in PE[yr]:
        col=GREEN if v<=20 else TEAL if v<=21.5 else GOLD if v<=22.5 else RUST
        row.append((f'{v:.1f}',col))
    hm.append(row)
table(s,0.5,4.55,8.2,hm,[0.7]+[0.625]*12,9.5,0.34)
flow(s,8.9,1.95,3.93,0.85,['Earnings up','PE low 19.3','FPIs back'],[TEAL,RUST,GREEN],10)
kpi(s,8.9,2.95,1.9,1.0,'+27%','Q2 FY27 earnings growth',TEAL,'^'); kpi(s,10.93,2.95,1.9,1.0,'+18%','Q1 FY27 earnings growth',BLUE,'^')
kpi(s,8.9,4.1,1.9,1.0,'19.3x','Oct-26 monthly median, low',RED,'v'); kpi(s,10.93,4.1,1.9,1.0,'20.9x','17 Dec; median 20.86',NAVY,'#')
kpi(s,8.9,5.25,1.9,1.0,'-2.5%','Nifty vs 2 Jan peak',GOLD,'v'); kpi(s,10.93,5.25,1.9,1.0,'3.15x','price-to-book',PURP,'#')
# ---------- 23 US yields
s=slide(5,'US yields are back near 5% as the Fed turned to hiking; the 2-year has risen 130bp from its end-2025 low','Left: month-end yields. Right: three snapshots of the yield curve.','Bloomberg, month-end; last point 17 Dec 2026.','Higher US yields lifted global rates; India followed.',tr='push')
chart(s,T.LINE,mo(y.index),{'2Y':y['USGG2YR Index'].round(2),'10Y':y['USGG10YR Index'].round(2),'30Y':y['USGG30YR Index'].round(2)},0.5,1.85,7.3,3.5,'US Treasury yields (%)',fmt='0.0',cols=[BLUE,TEAL,RUST])
chart(s,T.COLUMN_CLUSTERED,['2Y','10Y','30Y'],{'Dec 2024':[4.24,4.57,4.78],'Dec 2025':[3.47,4.17,4.84],'17 Dec 2026':[4.81,4.99,5.37]},8.0,1.85,4.83,3.5,'US yield curve snapshots (%)',lbl=True,fmt='0.00',cols=[MG,GOLD,NAVY],ymin=0)
kpi(s,0.5,5.5,3.0,0.8,'+134bp','2Y, Dec-25 to Dec-26',RED,'^'); kpi(s,3.6,5.5,3.0,0.8,'0.18pp','2s10s slope (0.69pp at Dec-25)',RUST,'-'); kpi(s,6.7,5.5,3.0,0.8,'5.30%','10Y high, 5 Oct',GOLD,'!'); kpi(s,9.8,5.5,3.03,0.8,'5.67%','30Y high, 7 Oct',PURP,'!')
# ---------- 24 India yields
s=slide(5,'India yields rose 100bp from the May 2025 low; the curve flattened as the RBI hiked at the front end','Left: month-end G-sec yields. Right: curve snapshots (5Y, 10Y) and the slope between them.','Bloomberg, month-end; India 1-year series not used (stale in source).','Costlier money at home shows up in the rupee and in forward premia: next.')
chart(s,T.LINE,mo(y.index),{'5Y G-sec':y['GIND5YR Index'].round(2),'10Y G-sec':y['GIND10YR Index'].round(2)},0.5,1.85,7.3,3.5,'India G-sec yields (%)',fmt='0.0',cols=[TEAL,RUST])
chart(s,T.COLUMN_CLUSTERED,['5Y','10Y'],{'Dec 2024':[6.72,6.76],'Dec 2025':[6.31,6.59],'17 Dec 2026':[7.11,7.24]},8.0,1.85,4.83,3.5,'India curve snapshots (%)',lbl=True,fmt='0.00',cols=[MG,GOLD,NAVY],ymin=0)
kpi(s,0.5,5.5,3.0,0.8,'+101bp','10Y from May-25 low (6.24%)',RED,'^'); kpi(s,3.6,5.5,3.0,0.8,'+80bp','5Y, Dec-25 to Dec-26',RUST,'^'); kpi(s,6.7,5.5,3.0,0.8,'0.13pp','10Y-5Y slope now (0.28pp Dec-25)',GOLD,'-'); kpi(s,9.8,5.5,3.03,0.8,'7.48%','10Y high, 26 Oct',PURP,'!')
# ---------- 25 USDINR
s=slide(6,'The rupee fell to 96.8 in May as oil and FPI outflows hit, then recovered to 92 when swap inflows and FPI buying arrived','Left: USD/INR at month-end. Right: the causal chain behind each leg.','Bloomberg (USD/INR, user-supplied); RBI; NSDL.','Swap inflows helped the recovery: the RBI\'s FCNR(B) swap window is the next slide.',tr='push')
chart(s,T.LINE,mo(fm.index),{'USD/INR':fm.usdinr.round(2)},0.5,1.85,7.4,3.6,'USD/INR (month-end)',fmt='0',cols=[RUST],ymin=80,ymax=100)
flow(s,8.1,1.95,4.73,0.85,['Oil shock, FPI exodus','Peak 96.83 (May)','Swap and FPI inflows: 92.27'],[RUST,RED,GREEN],10.5)
bul(s,8.1,2.95,4.73,2.5,'Drivers',['Down leg: Brent to $138, FPI outflows, record Rs 1.17 lakh cr in March','Up leg: $143.6bn swap inflows to 18 Sep, FPI inflows in Nov','RBI kept conditions orderly and curbed excessive volatility'],NAVY,11.5,'#')
kpi(s,0.5,5.6,3.0,0.75,'89.88','end-2025',BLUE,'$'); kpi(s,3.6,5.6,3.0,0.75,'96.83','peak, 20 May 2026',RED,'^'); kpi(s,6.7,5.6,3.0,0.75,'92.27','18 Dec 2026',GREEN,'v'); kpi(s,9.8,5.6,3.03,0.75,'+2.7%','USD/INR since end-2025',GOLD,'%')
# ---------- 26 FCNR
s=slide(6,'The FCNR(B) swap window pulled in $143.6bn and briefly pushed system liquidity to a Rs 11 lakh cr surplus; RBI then drained it','Top: how the swap works. Bottom: system liquidity, July-December 2026 (surplus above zero).','RBI swap facility data to 18 Sep 2026; RBI money market operations (india-open-data).','Draining that liquidity tightened rupee funding and lifted forward premia: the backstory for credit and deposits.')
flow(s,0.5,1.9,12.33,0.8,['Bank takes FCNR(B) deposit (3-5 years)','Sells USD to RBI at FBIL rate (spot leg)','RBI credits rupees: banking surplus rises','Reverse leg at maturity, same rate','1-year lock-in, no cancellation'],[BLUE,TEAL,RUST,PURP,GOLD],10.5)
chart(s,T.LINE,[d.strftime('%d-%b') for d in dfl.index],{'Net liquidity surplus (+) or deficit (-), Rs lakh cr':dfl.v.round(2)},0.5,2.8,7.5,3.55,'Banking system liquidity (Rs lakh cr; surplus positive)',fmt='0.0',cols=[BLUE])
kpi(s,8.2,2.85,2.3,0.95,'$143.6bn','inflows to 18 Sep',BLUE,'$'); kpi(s,10.55,2.85,2.28,0.95,'$133.0bn','of it FCNR(B)',TEAL,'$'); kpi(s,8.2,3.9,2.3,0.95,'Rs 11.2 lakh cr','peak surplus, early Sep',RUST,'^'); kpi(s,10.55,3.9,2.28,0.95,'-Rs 2.9 lakh cr','deficit, 16 Dec',RED,'v')
bul(s,8.2,4.95,4.63,1.4,'How RBI drained it',['OMO sales, FX swaps, VRRR, CRR tweaks'],NAVY,11,'#')
# ---------- 27 forward premia backstory
fw=fx.resample('W').last().dropna(subset=['prem_6m'])
s=slide(6,'Forward premia are the backstory: draining the swap-led surplus tightened rupee funding','Left: USD/INR forward premia. Right: the chain from the liquidity swing to funding costs.','Bloomberg (forward premia, user-supplied); RBI money market operations.','Tighter liquidity and costly funding feed straight into credit and deposit growth: next.')
chart(s,T.LINE,[d.strftime('%b-%y') for d in fw.index],{'6M premium (%)':fw.prem_6m.round(2),'1Y premium (%)':fw.prem_1y.round(2)},0.5,1.85,7.4,3.55,'USD/INR forward premia (% annualised)',fmt='0.0',cols=[RUST,BLUE])
bul(s,8.1,1.85,4.73,3.55,'What the Premia Say',['Premia rise when rupee liquidity tightens and swap demand outruns supply','Swap inflows built a Rs 11.2 lakh cr surplus; OMO sales, FX swaps and VRRR then drained it to a deficit','6M premium peaked at 5.85% on 26 Nov and is 4.74% now; 1Y is 4.19%','High premia raise the cost of rupee funds for banks and corporates'],RUST,11,'%')
flow(s,0.5,5.5,12.33,0.75,['Swap inflows: surplus','RBI drains liquidity','Rupee funding tightens','Forward premia rise','Loans cost more to fund'],[BLUE,TEAL,RUST,NAVY,GOLD],10.5)
# ---------- 28 credit-deposit and LCR
s=slide(6,'Credit growing 3 points faster than deposits is hard to sustain: tight liquidity and the LCR set the limit','Left: credit and deposit growth, y/y. Right: why the gap matters for liquidity and the Liquidity Coverage Ratio (LCR).','RBI scheduled commercial banks data (y/y on 26-fortnight lag); RBI money market operations; Basel III LCR minimum 100%.','Credit, deposits and liquidity all feed into the outlook: the last section.')
chart(s,T.LINE,[x[0].strftime('%b-%y') for x in cdr],{'Credit y/y (%)':[x[2]*100 for x in cdr],'Deposit y/y (%)':[x[1]*100 for x in cdr]},0.5,1.85,6.3,3.55,'Bank credit and deposit growth, y/y (%)',fmt='0',cols=[RUST,BLUE])
bul(s,7.0,1.85,5.83,3.55,'Concerns if the Gap Persists',['Loans funded by selling or running down liquid assets, shrinking the high-quality liquid assets (HQLA) that count for LCR','A liquidity deficit of Rs 2.9 lakh cr leaves little buffer for banks to absorb outflows','Banks may have to pay more for deposits and certificates of deposit, squeezing margins','Without faster deposit growth, credit growth must slow or lean on costlier wholesale funding','FCNR(B) deposits raised in the swap window add dollar-linked funding, with a one-year lock-in'],NAVY,10.5,'!')
kpi(s,0.5,5.5,3.0,0.8,'82.4%','credit-deposit ratio',BLUE,'#'); kpi(s,3.6,5.5,3.0,0.8,'+3pp','credit minus deposit growth',RUST,'+'); kpi(s,6.7,5.5,3.0,0.8,'-Rs 2.9 lakh cr','system liquidity, 16 Dec',NAVY,'-'); kpi(s,9.8,5.5,3.03,0.8,'100%','LCR regulatory minimum',TEAL,'%')
# ---------- 28 projections
s=slide(7,'Outlook for the first half of 2027: policy rates peak, growth diverges, the rupee drifts weaker as forwards imply','Projections combine official forecasts, market pricing and a scenario (marked). Not investment advice.','IMF WEO Oct 2026 (growth 2026/27); CME FedWatch; RBI (4 Dec 2026); Bloomberg forwards (implied 6M/1Y = spot x (1 + premium)); JPMorgan end-2027 target.','',tr='split')
chart(s,T.LINE,['Oct-26','Dec-26','Jan-27','Mar-27','Jun-27'],{'Fed upper bound: actual and market-implied':[4.0,4.25,4.5,4.5,4.5],'RBI repo: actual and mid-point scenario':[5.5,6.0,6.0,6.25,6.375]},0.5,1.85,4.15,2.85,'Policy rates: actual to Dec, then projection (%)',fmt='0.00',cols=[BLUE,RUST],ymin=3.5,ymax=6.5)
chart(s,T.COLUMN_CLUSTERED,['US','Euro area','China','India'],{'2026':[2.3,1.1,4.5,7.0],'2027':[2.3,1.2,4.0,7.0]},4.75,1.85,4.15,2.85,'Real GDP growth, IMF projections (%)',fmt='0.0',lbl=True,cols=[MG,NAVY],ymin=0)
chart(s,T.COLUMN_CLUSTERED,['Spot, 18 Dec','6M forward','1Y forward'],{'USD/INR':[92.27,round(92.27*(1+0.0474/2),2),round(92.27*(1+0.0419),2)]},8.99,1.85,3.84,2.85,'USD/INR: spot and market-implied forwards',fmt='0.0',lbl=True,cols=[RUST],ymin=88,ymax=98)
rows=[['Indicator','Now','View to mid-2027','Basis'],
['Fed funds, upper bound','4.25%',('4.50% by Jan; 4.75% by Nov-27',BLUE),'CME FedWatch, dots (median 4.6%)'],
['RBI repo','6.00%',('6.25-6.50%',RUST),'Expected +25 to 50bp over 6 months; RBI data-led'],
['India CPI','6.2% (Nov)',('5.8% in Q1 FY28',PURP),'RBI projection, 4 Dec 2026'],
['India GDP growth','7.9% (Q2 FY27)',('7.2% in Q1 FY28',TEAL),'RBI projection, 4 Dec 2026'],
['USD/INR','92.27',('94.5 (6M); 96.1 (1Y) implied',GOLD),'Forward premia; not a forecast'],
['Nifty 50','25,758',('29,000 end-2027 (+13%)',NAVY),'JPMorgan end-2027 target']]
table(s,0.5,4.8,12.33,rows,[2.4,1.5,4.0,4.43],10.5,0.3)
# ---------- thank you
s=P.slides.add_slide(BL); NUM[0]+=1
box(s,0,0,13.333,7.5,NAVY,shape=M.RECTANGLE); box(s,0.8,3.75,2.2,0.05,GOLD,shape=M.RECTANGLE)
txt(s,0.8,2.2,11.5,1.4,'Thank You',54,True,WHITE); txt(s,0.8,4.0,11,0.8,'Questions and discussion',22,False,MG)
for i,(sy,cc) in enumerate([('$',BLUE),('€',TEAL),('¥',RUST),('₹',GOLD)]): icon(s,9.4+i*0.85,5.9,sy,cc,0.65,22)
trans(s,'fade')

# ---------- animation pass
PNS='http://schemas.openxmlformats.org/presentationml/2006/main'
class IDS:
    n=2
def nid():
    IDS.n+=1; return IDS.n
def _set_vis(spid):
    return f'<p:set><p:cBhvr><p:cTn id="{nid()}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set>'
def eff_wipe(spid,dur,node,grp=True):
    g=' grpId="0"' if grp else ''
    return f'<p:par><p:cTn id="{nid()}" presetID="22" presetClass="entr" presetSubtype="8" fill="hold"{g} nodeType="{node}"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>{_set_vis(spid)}<p:animEffect transition="in" filter="wipe(left)"><p:cBhvr><p:cTn id="{nid()}" dur="{dur}"/><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:animEffect></p:childTnLst></p:cTn></p:par>'
def eff_fade(spid,dur,node):
    return f'<p:par><p:cTn id="{nid()}" presetID="10" presetClass="entr" presetSubtype="0" fill="hold" grpId="0" nodeType="{node}"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>{_set_vis(spid)}<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="{nid()}" dur="{dur}"/><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:animEffect></p:childTnLst></p:cTn></p:par>'
def eff_fadeout(spid,dur,node):
    return f'<p:par><p:cTn id="{nid()}" presetID="10" presetClass="exit" presetSubtype="0" fill="hold" grpId="0" nodeType="{node}"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:animEffect transition="out" filter="fade"><p:cBhvr><p:cTn id="{nid()}" dur="{dur}"/><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:animEffect><p:set><p:cBhvr><p:cTn id="{nid()}" dur="1" fill="hold"><p:stCondLst><p:cond delay="{dur-1}"/></p:stCondLst></p:cTn><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="hidden"/></p:to></p:set></p:childTnLst></p:cTn></p:par>'
def eff_move3(spid,tl1,tl2,r1,r2,dur,node):
    p=f'M 0 0 L {tl1[0]:.5f} {tl1[1]:.5f} L {tl2[0]:.5f} {tl2[1]:.5f} E'
    def an(attr):
        return (f'<p:anim calcmode="lin" valueType="num"><p:cBhvr><p:cTn id="{nid()}" dur="{dur}" fill="hold"/><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>{attr}</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst>'
          f'<p:tav tm="0"><p:val><p:strVal val="#{attr}"/></p:val></p:tav><p:tav tm="50000"><p:val><p:strVal val="#{attr}*{r1:.4f}"/></p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="#{attr}*{r2:.4f}"/></p:val></p:tav></p:tavLst></p:anim>')
    return (f'<p:par><p:cTn id="{nid()}" presetID="0" presetClass="path" presetSubtype="0" accel="0" decel="0" fill="hold" nodeType="{node}"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
      f'<p:animMotion origin="layout" path="{p}" pathEditMode="relative" rAng="0" ptsTypes="AAA"><p:cBhvr><p:cTn id="{nid()}" dur="{dur}" fill="hold"/><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>ppt_x</p:attrName><p:attrName>ppt_y</p:attrName></p:attrNameLst></p:cBhvr></p:animMotion>'
      +an('ppt_w')+an('ppt_h')+'</p:childTnLst></p:cTn></p:par>')
def eff_move2(spid,d1,d2,sc,dur,node):
    dx1,dy1=d1; dx2,dy2=d2
    return eff_move(spid,dx1,dy1,sc,dur,node,path=f'M 0 0 L {dx1:.5f} {dy1:.5f} L {dx1+dx2:.5f} {dy1+dy2:.5f} E',pts='AAA',acc='0')
def eff_move(spid,dx,dy,sc,dur,node,path=None,pts='AA',acc='30000'):
    return (f'<p:par><p:cTn id="{nid()}" presetID="0" presetClass="path" presetSubtype="0" accel="{acc}" decel="{acc}" fill="hold" nodeType="{node}"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
      f'<p:animMotion origin="layout" path="{path or f'M 0 0 L {dx:.5f} {dy:.5f} E'}" pathEditMode="relative" rAng="0" ptsTypes="{pts}"><p:cBhvr><p:cTn id="{nid()}" dur="{dur}" fill="hold"/><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>ppt_x</p:attrName><p:attrName>ppt_y</p:attrName></p:attrNameLst></p:cBhvr></p:animMotion>'
      f'<p:animScale><p:cBhvr><p:cTn id="{nid()}" dur="{dur}" fill="hold"/><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr><p:by x="{int(sc*100000)}" y="{int(sc*100000)}"/></p:animScale></p:childTnLst></p:cTn></p:par>')
def add_timing(sl,groups,bld):
    IDS.n=2
    body=''
    for delay,items in groups:
        inner=''.join(f(i==0 and 'afterEffect' or 'withEffect') for i,f in enumerate(items))
        body+=f'<p:par><p:cTn id="{nid()}" fill="hold"><p:stCondLst><p:cond delay="{delay}"/></p:stCondLst><p:childTnLst>{inner}</p:childTnLst></p:cTn></p:par>'
    xml=(f'<p:timing xmlns:p="{PNS}"><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>'
      f'<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>'
      f'<p:par><p:cTn id="{nid()}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond></p:stCondLst><p:childTnLst>{body}</p:childTnLst></p:cTn></p:par>'
      f'</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>'
      f'</p:childTnLst></p:cTn></p:par></p:tnLst><p:bldLst>{bld}</p:bldLst></p:timing>')
    sl._element.append(etree.fromstring(xml))
for idx,sl in enumerate(P.slides):
    charts=[sh for sh in sl.shapes if sh.has_chart]
    if idx==2: charts=[]
    elif not charts: continue
    groups=[]; bld=''; t=0
    is3=(idx==2)
    for k,sh in enumerate(charts):
        sid=sh.shape_id; dur=2200
        groups.append((t,[lambda nd,sid=sid,dur=dur:eff_wipe(sid,dur,nd)])); bld+=f'<p:bldGraphic spid="{sid}" grpId="0"><p:bldAsOne/></p:bldGraphic>'
        t+=dur+300 if not is3 else 0
    if is3:
        groups=[]; bld=''
        g=GDP_ANIM; nm=g['names']; LEG=4500
        items=[]
        for n in nm:
            x0,y0,d0=g['pos'](n,0); x1,y1,d1=g['pos'](n,1); x2,y2,d2=g['pos'](n,2); sid=g['bub'][n].shape_id
            tl=lambda x,y,d:(x-d/2,y-d/2); t0_=tl(x0,y0,d0); t1_=tl(x1,y1,d1); t2_=tl(x2,y2,d2)
            items.append(lambda nd,sid=sid,a=((t1_[0]-t0_[0])/13.333,(t1_[1]-t0_[1])/7.5),b=((t2_[0]-t1_[0])/13.333,(t2_[1]-t1_[1])/7.5),r1=d1/d0,r2=d2/d0:eff_move3(sid,a,b,r1,r2,2*LEG,nd))
        groups.append((1200,items))
        for k,t0 in ((1,1200+LEG),(2,1200+2*LEG)):
            ysid=g['yl'][k].shape_id; groups.append((t0,[lambda nd,ysid=ysid:eff_fade(ysid,600,nd)])); bld+=f'<p:bldP spid="{ysid}" grpId="0" animBg="1"/>'
    add_timing(sl,groups,bld)
P.save('/home/claude/out/US_EZ_China_India_Economy_Markets_Dec2026_v2.pptx'); print(NUM[0])
