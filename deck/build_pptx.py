import json, copy, pandas as pd
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.chart.data import CategoryChartData, BubbleChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.text import PP_ALIGN
from lxml import etree
S='/home/claude/handoff/deck/series/'
NAVY=RGBColor(0x1F,0x38,0x64); GREY=RGBColor(0x59,0x59,0x59)
PAL=[RGBColor(0x1F,0x4E,0x79),RGBColor(0x13,0x8D,0x90),RGBColor(0xC5,0x5A,0x11),RGBColor(0xB8,0x86,0x0B),RGBColor(0x70,0x30,0xA0),RGBColor(0x7F,0x7F,0x7F)]
P=Presentation(); P.slide_width=Inches(13.333); P.slide_height=Inches(7.5)
blank=P.slide_layouts[6]
def tx(s,x,y,w,h,t,sz=14,b=False,c=GREY,al=None):
    tb=s.shapes.add_textbox(Inches(x),Inches(y),Inches(w),Inches(h)); tf=tb.text_frame; tf.word_wrap=True
    lines=t if isinstance(t,list) else [t]
    for i,l in enumerate(lines):
        p=tf.paragraphs[0] if i==0 else tf.add_paragraph()
        r=p.add_run(); r.text=l; r.font.size=Pt(sz); r.font.bold=b; r.font.color.rgb=c; r.font.name='Calibri'
        p.space_after=Pt(6)
        if al: p.alignment=al
    return tb
def slide(label,head,src=None,notes=None):
    s=P.slides.add_slide(blank)
    tx(s,0.6,0.3,12,0.35,label.upper(),11,True,PAL[2])
    tx(s,0.6,0.62,12.1,1.0,head,24,True,NAVY)
    ln=s.shapes.add_connector(1,Inches(0.6),Inches(1.55),Inches(12.7),Inches(1.55)); ln.line.color.rgb=NAVY; ln.line.width=Pt(1)
    if src: tx(s,0.6,7.0,12,0.35,'Source: '+src,9,False,GREY)
    if notes: s.notes_slide.notes_text_frame.text=notes
    # fade transition
    tr=etree.fromstring('<p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" spd="med"><p:fade/></p:transition>')
    s._element.insert(list(s._element).index(s._element.find('{http://schemas.openxmlformats.org/presentationml/2006/main}cSld'))+2,tr) if s._element.find('{http://schemas.openxmlformats.org/presentationml/2006/main}clrMapOvr') is not None else s._element.append(tr)
    return s
def chart(s,kind,cats,series,x=0.6,y=1.75,w=8.2,h=5.1,legend=True,fmt=None,title=None,lbl=False,colors=None):
    cd=CategoryChartData(); cd.categories=cats
    for n,v in series.items(): cd.add_series(n,[None if pd.isna(a) else float(a) for a in v])
    gf=s.shapes.add_chart(kind,Inches(x),Inches(y),Inches(w),Inches(h),cd); ch=gf.chart
    ch.font.size=Pt(11); ch.font.name='Calibri'
    ch.has_legend=legend and len(series)>1
    if ch.has_legend: ch.legend.position=XL_LEGEND_POSITION.BOTTOM; ch.legend.include_in_layout=False
    if title: ch.has_title=True; ch.chart_title.text_frame.text=title; ch.chart_title.text_frame.paragraphs[0].runs[0].font.size=Pt(12)
    else: ch.has_title=False
    va=ch.value_axis; va.major_gridlines.format.line.color.rgb=RGBColor(0xD9,0xD9,0xD9); va.format.line.fill.background()
    if kind==XL_CHART_TYPE.COLUMN_CLUSTERED:
        from pptx.enum.chart import XL_TICK_LABEL_POSITION
        ch.category_axis.tick_label_position=XL_TICK_LABEL_POSITION.LOW
        if all((a is None or a>=0) for v in series.values() for a in v): va.minimum_scale=0
    if fmt: va.tick_labels.number_format=fmt; va.tick_labels.number_format_is_linked=False
    for i,pl in enumerate(ch.plots[0].series):
        c=(colors or PAL)[i%6]
        if kind in (XL_CHART_TYPE.LINE,):
            pl.format.line.color.rgb=c; pl.format.line.width=Pt(2.25); pl.smooth=False
        else: pl.format.fill.solid(); pl.format.fill.fore_color.rgb=c
    if lbl:
        ch.plots[0].has_data_labels=True; dl=ch.plots[0].data_labels; dl.font.size=Pt(10); 
        if fmt: dl.number_format=fmt; dl.number_format_is_linked=False
    if kind==XL_CHART_TYPE.LINE:
        ch.category_axis.tick_labels.font.size=Pt(10)
        ca=ch.category_axis._element; 
        for tag,val in (('tickLblSkip',max(1,len(cats)//10)),('tickMarkSkip',max(1,len(cats)//10))):
            e=etree.SubElement(ca,'{http://schemas.openxmlformats.org/drawingml/2006/chart}'+tag); e.set('val',str(val))
    return ch
def bullets(s,x,y,w,h,head,items,col=NAVY):
    tx(s,x,y,w,0.4,head,15,True,col); tx(s,x,y+0.45,w,h,['• '+i for i in items],13)
def cards(s,pairs,x=9.1,y=1.9,w=3.7):
    for k,(big,small) in enumerate(pairs):
        yy=y+k*1.55
        tx(s,x,yy,w,0.7,big,28,True,PAL[k%4]); tx(s,x,yy+0.65,w,0.8,small,12)
mo=lambda idx:[d.strftime('%b-%y') for d in idx]
rd=lambda f:pd.read_csv(S+f,index_col=0,parse_dates=True)
# 1 title
s=P.slides.add_slide(blank)
tx(s,0.9,2.3,11.5,1.5,'US, Eurozone, China and India: economy and markets',38,True,NAVY)
tx(s,0.9,4.0,11.5,0.8,'Fed and RBI tightening, the AI trade, FPI flows, yields, rupee and liquidity',20,False,GREY)
tx(s,0.9,5.2,11.5,0.5,'December 2026  |  Data as of 17-18 Dec 2026',14,False,PAL[2])
# 2 GDP bubble
s=slide('Big picture','India grows fastest but is a fraction of the size of the US and China','IMF WEO Oct 2026 (via CEOWorld). Euro area shown as DE+FR+IT+ES only; replace with full total.')
bd=BubbleChartData()
for n,xv,yv,z in [('US',32642,2.3,32642),('China',21546,4.5,21546),('India',4060,7.0,4060),('Euro area (big 4)',13812,1.1,13812)]:
    se=bd.add_series(n); se.add_data_point(xv,yv,z)
gf=s.shapes.add_chart(XL_CHART_TYPE.BUBBLE,Inches(0.6),Inches(1.75),Inches(8.2),Inches(5.1),bd); ch=gf.chart; ch.has_legend=True; ch.legend.position=XL_LEGEND_POSITION.BOTTOM; ch.legend.include_in_layout=False
ch.font.size=Pt(11)
for i,se in enumerate(ch.plots[0].series): se.format.fill.solid(); se.format.fill.fore_color.rgb=PAL[i]
ch.category_axis.has_title=True; ch.category_axis.axis_title.text_frame.text='Nominal GDP 2026 ($bn)'; ch.value_axis.has_title=True; ch.value_axis.axis_title.text_frame.text='Real growth 2026 (%)'
ch.value_axis.minimum_scale=0; ch.value_axis.maximum_scale=9; ch.category_axis.minimum_scale=0; ch.category_axis.maximum_scale=40000
cards(s,[('7.0%','India real growth 2026 (IMF), on a $4.1tn base'),('4.5%','China growth, $21.5tn economy'),('2.3% / 1.1%','US / euro area growth'),('3.1%','World growth 2026')])
# 3 oil
s=slide('Common shock','The Hormuz oil shock drives inflation and policy in all four economies','Brent path as in earlier outlook deck (selected dates).')
chart(s,XL_CHART_TYPE.COLUMN_CLUSTERED,['1 Jan','27 Feb','7 Apr','early Jul','Oct (peak area)','16 Dec'],{'Brent ($/bbl)':[61,71,138,70,135,86]},lbl=True,fmt='0')
cards(s,[('+41%','Brent change in 2026 so far'),('$138','peak, 7 Apr'),('$86','16 Dec')])
# 4-7 economies
def econ(label,head,pos,neg,cats,vals,name,fmt,src,cards_=None):
    s=slide(label,head,src)
    bullets(s,0.6,1.75,4.1,2.5,'Positives',pos,PAL[1]); bullets(s,0.6,4.35,4.1,2.5,'Negatives',neg,PAL[2])
    chart(s,XL_CHART_TYPE.COLUMN_CLUSTERED,cats,{name:vals},x=5.0,y=1.75,w=7.8,h=5.1,fmt=fmt,lbl=True)
econ('United States','US growth is solid, but inflation is high and the labour market is cooling',
 ['Q3 GDP 4.3% annualised (Q1 2.1%, Q2 2.2%)','AI-linked capex and strong services','Fed is acting early on inflation'],
 ['CPI 3.7% in Nov, PCE 3.8% in Oct','Payrolls -6k in Nov; unemployment 4.0%','10-year yield near 5%; S&P 8% below its 6 Oct record'],
 ['Q1','Q2','Q3'],[2.1,2.2,4.3],'GDP, % q/q annualised','0.0','Earlier outlook deck; BEA; Bloomberg.')
econ('Eurozone','Eurozone growth is slow and energy keeps inflation high',
 ['Q3 GDP +0.4% q/q','Core HICP 2.4%','Stoxx 600 up 25% since Dec 2024'],
 ['HICP 3.7% in Nov, energy +18.1%','Growth near 1.1% for 2026 (IMF)','France-Germany spread 125bp (176bp in Oct)'],
 ['Q1','Q2','Q3'],[0.0,0.6,0.4],'GDP, % q/q','0.0','Earlier outlook deck; Eurostat; IMF.')
econ('China','China is held up by exports while the property and domestic demand stay weak',
 ['Q3 GDP +4.5% y/y; Q2 4.3%','Exports and chip/electronics strong; surplus above $1.2tn','Net exports gave 1.8pp of Q3 growth'],
 ['Property investment -20.6%, fixed assets -7.2% (Jan-Sep)','Weak consumption; IMF urges fiscal support','CSI 300 is 21% below its 22 Jun peak'],
 ['Q2 2026','Q3 2026'],[4.3,4.5],'GDP, % y/y','0.0','NBS; IMF; Bloomberg.')
econ('India','India has the best growth, but inflation is back above the RBI band',
 ['Real GDP 7.9% in Q2 FY27','Bank credit +20% y/y; Q2 FY27 earnings +27%','Nifty PE 21, near 5-year median'],
 ['CPI 6.1-6.2% (Oct-Nov), food 9%','Trade deficit $49.6bn in Nov','Rupee weak in 2026; Nifty -2.5% from Jan peak'],
 ['Q1 FY26','Q2 FY26','Q3 FY26','Q4 FY26','Q1 FY27','Q2 FY27'],[6.9,8.1,7.7,8.6,7.8,7.9],'Real GDP, % y/y','0.0','MoSPI; earlier outlook deck; RBI.')
# 8 Fed path
s=slide('US Federal Reserve','The Fed has hiked twice since September and holds a hawkish dot plot','FOMC statements and SEP (9 Dec 2026). Chair Warsh gives no forward guidance and submits no dot.')
chart(s,XL_CHART_TYPE.LINE,['Jul','Aug','Sep','Oct','Nov','Dec'],{'Fed funds, upper bound (%)':[3.75,3.75,4.00,4.00,4.00,4.25]},fmt='0.00',w=7.2)
bullets(s,8.1,1.75,4.7,5,'What happened',['16 Sep: +25bp to 3.75-4.00%, first hike in 3+ years, unanimous','28 Oct: hold, 10-2; Cook and Hammack wanted a hike','9 Dec: +25bp to 4.00-4.25%, 12-0','Median dot: 4.6% for 2027 (two more hikes), 4.1% 2028, 3.4% longer run'])
# 9 Fed members
s=slide('US Federal Reserve','Analyst view: the committee leans hawkish, led by Hammack, Logan and Kashkari','Analyst assessment from public votes, dissents and speeches. Not an official measure. Presenter to review.')
names=['Hammack','Logan','Kashkari','Cook','Waller','Warsh (Chair)']
chart(s,XL_CHART_TYPE.COLUMN_CLUSTERED,names,{'Hawkishness (1 dovish to 5 hawkish)':[5,4.5,4.5,4,4,3.5]},fmt='0.0',lbl=True,w=7.6)
bullets(s,8.4,1.75,4.4,5,'Evidence',['Hammack, Kashkari, Logan dissented for a hike in July','Cook shifted hawkish in Oct','Waller: 2-3 more hikes in 2027, "appropriately hawkish" dots','Warsh: no forward guidance, data-led','Other members not scored'])
# 10 Fed outlook
s=slide('US Federal Reserve','Next six months: markets price a January hike and more in 2027','Kalshi; CME FedWatch (7 Dec 2026). Pricing moves daily.')
cards(s,[('~70-80%','chance of a hike on 26-27 Jan (prediction markets)'),('76.5%','chance of 50bp+ more by Nov 2027 (CME, 7 Dec)'),('42.4%','chance of 3+ hikes in 2027')],x=0.8,w=5.5)
bullets(s,7.0,1.8,5.8,5,'Watch list',['Jan 26-27 FOMC: first meeting of 2027','CPI and PCE: Nov CPI 3.7%','Oil: Brent near $86','Fewer meetings in 2027 (seven)','Waller sees a cut only late 2027, if data allow'])
# 11 RBI path
s=slide('Reserve Bank of India','The RBI reversed course: 75bp of hikes in two meetings','RBI MPC resolutions, 7 Oct and 4 Dec 2026.')
chart(s,XL_CHART_TYPE.LINE,['Jul','Aug','Sep','Oct','Nov','Dec'],{'RBI repo rate (%)':[5.25,5.25,5.25,5.5,5.5,6.0]},fmt='0.00',w=7.2)
bullets(s,8.1,1.75,4.7,5,'What happened',['Aug: hold at 5.25%, neutral stance','7 Oct: +25bp to 5.50%, 6-0; stance to calibrated tightening (Kumar, Singh dissent on stance)','4 Dec: +50bp to 6.00%, 5-1 on size','SDF 5.75%, MSF 6.25%','Dec CPI path: FY27 5.3%, Q3 6.3%, Q4 6.1%'])
# 12 MPC scores
s=slide('Reserve Bank of India','Analyst view: four of six MPC members lean hawkish; Kumar and Singh stay dovish','Analyst sentiment note on MPC minutes (June, Aug 2026); original scale -5..+5 (+ dovish) converted: score = 3 - 0.4 x original. Oct/Dec to be re-scored from minutes.')
mem=['Malhotra (Gov)','S. Bhattacharya','I. Bhattacharyya','Gupta','Singh','Kumar']
jun=[-0.5,-1.5,0.0,2.0,2.5,1.5]; aug=[-0.5,-2.0,-0.5,-1.0,1.0,1.5]
f=lambda a:[round(3-0.4*v,1) for v in a]
chart(s,XL_CHART_TYPE.COLUMN_CLUSTERED,mem,{'June 2026':f(jun),'August 2026':f(aug)},fmt='0.0',lbl=True,w=8.2)
bullets(s,9.0,1.75,3.8,5,'Reading it',['1 = very dovish, 5 = very hawkish','Committee average moved from 2.7 to 3.1','Kumar and Singh stayed the most dovish; both dissented on stance in Oct','Kumar wanted +25bp, not +50bp, in Dec'])
# 13 Governor
s=slide('Reserve Bank of India','The Governor has turned clearly hawkish since August','RBI MPC minutes (21 Oct 2026) and Dec policy statement.')
bullets(s,0.6,1.8,6,5,'In his words (Oct minutes)',['Rate cuts are "off the table"','Signs of generalisation of inflation','37% of CPI items above 4% in Aug, vs 20% in March','A further increase might be needed'])
bullets(s,6.9,1.8,5.8,5,'Dec policy',['Act decisively to anchor expectations','Size and length of the cycle depend on data','CPI 6.1% in Oct, first time above 6% in two years','Analyst hawkishness: 3.2 in Aug; higher since (to be re-scored from Dec minutes)'],PAL[2])
# 14 RBI outlook
s=slide('Reserve Bank of India','Next six months: one more hike is possible; cuts are unlikely before late 2027','RBI projections (4 Dec 2026). Meeting dates per RBI calendar. Views are the presenter\'s to confirm.')
chart(s,XL_CHART_TYPE.COLUMN_CLUSTERED,['FY27','Q3 FY27','Q4 FY27','Q1 FY28','Q2 FY28'],{'RBI CPI projection (%)':[5.3,6.3,6.1,5.8,5.3]},fmt='0.0',lbl=True,w=6.8)
bullets(s,7.7,1.8,5.1,5,'Calendar and drivers',['MPC 3-5 Feb 2027, then April and June','Inflation stays above 5.5% till Q1 FY28','Growth projection FY27: 7.5%','FX: RBI keeps conditions orderly and curbs excessive volatility'])
# 15 indices
ix=rd('indices_rebased_monthend.csv'); ix.index=ix.index.where(ix.index<'2026-12-31',pd.Timestamp('2026-12-17'))
s=slide('Global equities','Two years of AI-led gains: semiconductors doubled while India and China lagged','Bloomberg. Month-end, 31 Dec 2024 = 100; last point 17 Dec 2026.')
chart(s,XL_CHART_TYPE.LINE,mo(ix.index),{'S&P 500':ix.iloc[:,0].round(1),'Nasdaq 100':ix.iloc[:,1].round(1),'SOX':ix.iloc[:,2].round(1),'Stoxx 600':ix.iloc[:,3].round(1),'CSI 300':ix.iloc[:,4].round(1),'Nifty 50':ix.iloc[:,5].round(1)},w=8.6,fmt='0')
cards(s,[('+104%','SOX (semiconductors)'),('+22%','S&P 500'),('+8.5%','Nifty 50'),('+1.5%','CSI 300')],x=9.6,w=3.2)
# 16 AI winners
ai=rd('aistocks_monthend.csv'); ai.index=ai.index.where(ai.index<'2026-12-31',pd.Timestamp('2026-12-17')); ai=ai.drop(columns=['SNDK US Equity']); ai=(ai/ai.iloc[0]*100).round(0)
s=slide('The AI trade','Memory and power stocks rose 5-10x; the move dwarfed every other equity story','Bloomberg. 31 Dec 2024 = 100, month-end.')
chart(s,XL_CHART_TYPE.LINE,mo(ai.index),{'GE Vernova':ai.iloc[:,0],'Micron':ai.iloc[:,1],'SK Hynix':ai.iloc[:,2],'Vistra':ai.iloc[:,3],'Constellation':ai.iloc[:,4],'Lumen':ai.iloc[:,5]},w=8.6,fmt='0')
cards(s,[('+922%','Micron since Dec 2024'),('+604%','SK Hynix'),('+145%','GE Vernova'),('+2,046%','SanDisk since Feb 2025')],x=9.6,w=3.2)
# 17 cracks
s=slide('The AI trade','Since June the leaders have cracked and the index peaks are behind us','Bloomberg, 17 Dec 2026 vs peak close.')
nm=['SanDisk','SK Hynix','CSI 300','SOX','Micron','GE Vernova','Nasdaq 100','S&P 500','Nifty 50']
dd=[-66.9,-58.6,-21.1,-30.4,-29.1,-31.5,-12.2,-8.0,-2.5]
chart(s,XL_CHART_TYPE.COLUMN_CLUSTERED,nm,{'Decline from peak (%)':dd},fmt='0.0',lbl=True,w=8.6,colors=[PAL[2]])
bullets(s,9.4,1.8,3.4,5,'Peaks',['Memory and chips: 22-25 Jun','S&P, Nasdaq: 6 Oct','Nifty: 2 Jan','Money rotates to cheaper markets'])
# 18 FPI AUC
a=pd.read_csv(S+'nsdl_fpi_auc_totals.csv')
s=slide('India equities and FPIs','FPI equity holdings fell by Rs 12 lakh cr to March 2026, then rebuilt','NSDL (fpi.nsdl.in), AUC all categories. Months available only; Apr-26 and gaps not included.')
chart(s,XL_CHART_TYPE.COLUMN_CLUSTERED,[pd.to_datetime(m).strftime('%b-%y') for m in a.month],{'FPI equity AUC (Rs lakh cr)':(a.equity_auc_cr/1e5).round(1)},fmt='0.0',lbl=True,w=8.6)
cards(s,[('Rs 74.3 lakh cr','Equity AUC, Dec 2025'),('Rs 62.5 lakh cr','Mar 2026 low'),('Rs 73.7 lakh cr','Nov 2026')],x=9.6,w=3.2)
# 19 flows
s=slide('India equities and FPIs','AI pulled global money out of India: record outflows in 2025 and again in March 2026','NSDL / press reports of monthly net equity flows. Months shown are those collected.')
mf=['Feb-26','Mar-26','Apr-26','May-26','Sep-26','Oct-26','Nov-26']; fv=[0.23,-1.17,-0.61,-0.33,-0.36,-0.35,1.55]
chart(s,XL_CHART_TYPE.COLUMN_CLUSTERED,mf,{'FPI net equity flow (Rs lakh cr)':fv},fmt='0.00',lbl=True,w=8.6)
bullets(s,9.4,1.8,3.4,5,'Why',['2025 outflow about Rs 1.6 lakh cr (record)','Mar-26: record Rs 1.17 lakh cr','Capital chased AI earnings growth','Nov-26: record Rs 1.55 lakh cr inflow'])
# 20 PE
s=slide('India equities','Valuations de-rated to the 5-year low in October despite strong earnings','NSE, Bloomberg. Nifty trailing PE.')
chart(s,XL_CHART_TYPE.COLUMN_CLUSTERED,['Sep 2024','5y median','30 Oct 2026 (5y low)','11 Dec 2026','10y median'],{'Nifty PE (x)':[24.3,21.8,19.3,21.1,23.2]},fmt='0.0',lbl=True,w=8.2)
cards(s,[('+27%','Q2 FY27 earnings growth'),('+18%','Q1 FY27'),('-2.5%','Nifty from 2 Jan high')],x=9.2,w=3.6)
# 21 money returning
s=slide('India equities','Now AI is wobbling, FPIs are coming back','NSDL / press reports.')
bullets(s,0.6,1.8,6,5,'What changed',['Nov: record monthly FPI inflow, India best market of the month','Dec so far: +Rs 16.7k cr (to 13 Dec)','FY27 equity flows turned positive','Calendar 2026 outflow cut to about Rs 1.26 lakh cr from nearly Rs 3 lakh cr'])
bullets(s,6.9,1.8,5.8,5,'Why',['AI leaders down 30-60% from peaks','India earnings growth strong, PE near median','Limited AI exposure now helps','Rupee steadier at 92'],PAL[1])
# 22 US yields
y=rd('yields_monthend.csv'); y.index=y.index.where(y.index<'2026-12-31',pd.Timestamp('2026-12-17'))
s=slide('US debt market','US yields are back near 5% as the Fed turned to hiking','Bloomberg, month-end; last point 17 Dec 2026.')
chart(s,XL_CHART_TYPE.LINE,mo(y.index),{'2Y':y['USGG2YR Index'].round(2),'10Y':y['USGG10YR Index'].round(2),'30Y':y['USGG30YR Index'].round(2)},w=8.4,fmt='0.0')
cards(s,[('4.81%','2Y, from 3.47% at end-2025'),('4.99%','10Y; high 5.30% on 5 Oct'),('5.37%','30Y')],x=9.4,w=3.4)
# 23 India yields
s=slide('India debt market','India 10-year yield rose 100bp from the May 2025 low as the RBI turned','Bloomberg, month-end. India 1-year series not shown.')
chart(s,XL_CHART_TYPE.LINE,mo(y.index),{'5Y G-sec':y['GIND5YR Index'].round(2),'10Y G-sec':y['GIND10YR Index'].round(2)},w=8.4,fmt='0.0')
cards(s,[('7.25%','10Y; high 7.48% on 26 Oct'),('7.11%','5Y; was 6.31% at end-2025'),('6.24%','10Y low, 28 May 2025')],x=9.4,w=3.4)
# 24 USDINR
fx=pd.read_csv(S+'fx_daily.csv',index_col=0,parse_dates=True); fm=fx.resample('ME').last(); fm.index=fm.index.where(fm.index<'2026-12-31',pd.Timestamp('2026-12-17'))
s=slide('India FX','The rupee weakened to 96.8 in May, then recovered to 92','User-supplied Bloomberg data. Month-end spot.')
chart(s,XL_CHART_TYPE.LINE,mo(fm.index),{'USD/INR':fm.usdinr.round(2)},w=8.4,fmt='0',colors=[PAL[2]])
cards(s,[('96.83','peak, 20 May 2026'),('92.27','18 Dec 2026'),('89.88','end-2025')],x=9.4,w=3.4)
# 25 FCNR + liquidity
L=[json.loads(l) for l in open('/home/claude/data/iod_data/liquidity/parsed/mmo.jsonl')]
dfl=pd.DataFrame({'d':[pd.to_datetime(x['as_on']) for x in L],'v':[-x['net_liquidity_injected']/1e5 for x in L]}).set_index('d').resample('W').last().dropna()
s=slide('India FX and liquidity','FCNR(B) swaps created a Rs 11 lakh cr liquidity surplus that has now turned into a deficit','RBI money market operations; RBI swap facility data (to 18 Sep 2026). Surplus shown positive.')
chart(s,XL_CHART_TYPE.LINE,[d.strftime('%d-%b') for d in dfl.index],{'Net liquidity surplus (+) / deficit (-), Rs lakh cr':dfl.v.round(2)},w=7.6,fmt='0.0')
bullets(s,8.4,1.75,4.4,5.1,'Mechanics',['Window 8 Jun to 31 Aug (closed early)','Buy/sell USD-INR swap with RBI, 1-year lock-in','Inflows $143.6bn (FCNR(B) $133.0bn)','Surplus peaked about Rs 11.2 lakh cr in early Sep (RBI data)','RBI drained it with OMO sales, swaps, VRRR','Deficit Rs 2.9 lakh cr on 16 Dec'])
# 26 forwards
fw=fx.resample('W').last().dropna(subset=['prem_6m'])
s=slide('India FX','High forward premia made swapping dollars into rupee funds costly and pushed money out','User-supplied Bloomberg data. Weekly; 1Y series starts Dec 2025.')
chart(s,XL_CHART_TYPE.LINE,[d.strftime('%b-%y') for d in fw.index],{'6M premium (%)':fw.prem_6m.round(2),'1Y premium (%)':fw.prem_1y.round(2)},w=8.4,fmt='0.0')
cards(s,[('5.85%','6M premium peak, 26 Nov'),('4.74%','6M premium, 18 Dec'),('1.75%','6M premium, Jun 2025')],x=9.4,w=3.4)
# 27 credit deposit
cdw=__import__('openpyxl').load_workbook('/home/claude/out/Macro_Deck_Chart_Data.xlsx',data_only=True)['7_Credit_deposit']
r=[(c[0].value,c[3].value,c[4].value) for c in cdw.iter_rows(min_row=29) if c[3].value is not None][::2]
s=slide('India banking','Credit growth of 20% runs ahead of deposits, lifting the credit-deposit ratio to 82%','RBI scheduled commercial banks data (provisional); y/y on 26-fortnight lag.')
chart(s,XL_CHART_TYPE.LINE,[x[0].strftime('%b-%y') for x in r],{'Credit y/y (%)':[x[2]*100 for x in r],'Deposit y/y (%)':[x[1]*100 for x in r]},w=8.4,fmt='0')
cards(s,[('20.1%','credit y/y, 15 Nov'),('17.4%','deposits y/y'),('82.4%','credit-deposit ratio')],x=9.4,w=3.4)
# 28 so what
s=slide('So what for clients','Higher rates, costly hedges and tighter liquidity shape corporate funding','Presenter view; confirm before use.')
bullets(s,0.6,1.8,6,5,'Funding',['Rates up: repo 6.00%, 10Y G-sec 7.25%','Credit growth 20% vs deposits 17%: banks need funds','Liquidity now in deficit: expect firmer short rates'])
bullets(s,6.9,1.8,5.8,5,'FX and markets',['Forward premia near 4-5%: hedging is costly','USD borrowers swapped to INR face high cost','FPIs returning: equity raising window reopens','Watch: Fed 27 Jan, RBI 3-5 Feb'],PAL[2])
P.save('/home/claude/out/US_EZ_China_India_Economy_Markets_Dec2026.pptx'); print(len(P.slides))
