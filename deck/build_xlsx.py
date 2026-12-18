import json, pandas as pd, openpyxl
from openpyxl import Workbook
from openpyxl.chart import LineChart, BarChart, BubbleChart, Reference, Series
from openpyxl.styles import Font, PatternFill
S='/home/claude/handoff/deck/series/'
LQ='/home/claude/data/iod_data/liquidity/parsed/mmo.jsonl'
OUT='/home/claude/out/Macro_Deck_Chart_Data.xlsx'
wb=Workbook(); wb.remove(wb.active)
F=Font(name='Arial',size=10); H=Font(name='Arial',size=10,bold=True,color='FFFFFF'); HF=PatternFill('solid',fgColor='1F3864')
def sheet(name,df,note,idx_fmt='dd-mmm-yy',pos='H2',w=22,h=11,title=None,kind='line',ytitle=None,log=False,cols=None,secondary=None):
    ws=wb.create_sheet(name)
    ws.append([df.index.name or 'Date']+list(df.columns))
    for c in ws[1]: c.font=H; c.fill=HF
    for i,r in df.iterrows():
        ws.append([i.to_pydatetime() if hasattr(i,'to_pydatetime') else i]+[None if pd.isna(v) else float(v) for v in r])
    for row in ws.iter_rows(min_row=2):
        row[0].number_format=idx_fmt
        for c in row: c.font=F
    ws.column_dimensions['A'].width=12
    n=len(df)+1
    ws.cell(row=1,column=len(df.columns)+3,value=note).font=Font(name='Arial',size=9,italic=True)
    ch=BarChart() if kind=='bar' else LineChart()
    ch.title=title or name; ch.width=w; ch.height=h; ch.roundedCorners=False
    ch.legend.overlay=False; ch.x_axis.delete=False; ch.y_axis.delete=False
    if ytitle: ch.y_axis.title=ytitle
    if log: ch.y_axis.scaling.logBase=10
    ch.x_axis.number_format='mmm-yy'; ch.x_axis.tickLblSkip=max(1,n//12)
    ch.add_data(Reference(ws,min_col=2,max_col=len(df.columns)+1,min_row=1,max_row=n),titles_from_data=True)
    ch.set_categories(Reference(ws,min_col=1,min_row=2,max_row=n))
    if kind=='line':
        for s in ch.series: s.smooth=False; s.graphicalProperties.line.width=19000
    ws.add_chart(ch,pos if pos else 'H2')
    return ws
def rd(f):
    d=pd.read_csv(S+f,index_col=0,parse_dates=True); d.index=d.index.where(d.index<'2026-12-31',pd.Timestamp('2026-12-17')); return d
ix=rd('indices_rebased_monthend.csv').round(2); ix.index.name='Month-end'
ix.columns=['S&P 500','Nasdaq 100','SOX (semis)','Stoxx 600','CSI 300','Nifty 50']
sheet('1_Indices_rebased',ix,'31-Dec-2024=100, month-end. Source: Bloomberg export (user upload). Last point 17-Dec-2026.',title='Index performance, 31 Dec 2024 = 100',pos='J2')
ai=rd('aistocks_monthend.csv'); ai=ai.drop(columns=['SNDK US Equity'])
ai=(ai/ai.iloc[0]*100).round(1); ai.columns=['GE Vernova','Micron','SK Hynix','Vistra','Constellation','Lumen']; ai.index.name='Month-end'
sheet('2_AI_stocks_rebased',ai,'31-Dec-2024=100, month-end; log axis. SanDisk omitted (listed Feb-25). GE Vernova starts later in some months (blank=n/a). Source: Bloomberg export.',title='AI-trade winners, 31 Dec 2024 = 100 (log)',log=True,pos='J2')
y=rd('yields_monthend.csv'); u=y[['USGG2YR Index','USGG10YR Index','USGG30YR Index']]; u.columns=['2Y','10Y','30Y']; u.index.name='Month-end'
sheet('3_UST_yields',u.round(3),'% p.a., month-end. Source: Bloomberg export.',title='US Treasury yields (%)',pos='G2')
g=y[['GIND5YR Index','GIND10YR Index']]; g.columns=['5Y G-sec','10Y G-sec']; g.index.name='Month-end'
sheet('4_India_yields',g.round(3),'% p.a., month-end. India 1Y series dropped (stale/flat in source, per user). Source: Bloomberg export.',title='India G-sec yields (%)',pos='G2')
fx=pd.read_csv(S+'fx_daily.csv',index_col=0,parse_dates=True); fx.index.name='Date'
sheet('5_USDINR',fx[['usdinr']].rename(columns={'usdinr':'USD/INR'}).dropna(),'Daily spot. Source: user-supplied Bloomberg export.',title='USD/INR',pos='D2')
sheet('6_Fwd_premia',fx[['prem_6m','prem_1y']].dropna(how='all').rename(columns={'prem_6m':'6M premium %','prem_1y':'1Y premium %'}),'Annualised forward premia, %. 1Y starts 18-Dec-2025. Source: user-supplied.',title='USD/INR forward premia (%)',pos='E2')
# credit deposit
cd=openpyxl.load_workbook('/mnt/user-data/uploads/3503872d-Bank_credit_-_deposit_data.xlsx',data_only=True).active
rows=[(r[1],r[2],r[3]) for r in cd.iter_rows(min_row=7,values_only=True) if r[1] is not None and r[2] is not None]
ws=wb.create_sheet('7_Credit_deposit'); ws.append(['Fortnight','Deposits (Rs cr)','Credit (Rs cr)','Deposit y/y','Credit y/y','CD ratio'])
for c in ws[1]: c.font=H; c.fill=HF
rows=sorted(rows,key=lambda r:r[0])
for i,r in enumerate(rows):
    n=i+2; ws.append([r[0],r[1],r[2]]+([f'=B{n}/B{n-26}-1',f'=C{n}/C{n-26}-1'] if i>=26 else [None,None])+[f'=C{n}/B{n}'])
    ws.cell(n,1).number_format='dd-mmm-yy'
    for k in (4,5,6): ws.cell(n,k).number_format='0.0%'
    for k in (2,3): ws.cell(n,k).number_format='#,##0'
n=len(rows)+1
ws.cell(1,8,'y/y uses 26-fortnight lag (approx. 1 year). Source: RBI data supplied by user (scheduled commercial banks, provisional).').font=Font(name='Arial',size=9,italic=True)
ch=LineChart(); ch.title='Credit vs deposit growth, y/y'; ch.width=22; ch.height=11; ch.roundedCorners=False; ch.legend.overlay=False; ch.x_axis.delete=False; ch.y_axis.delete=False
ch.add_data(Reference(ws,min_col=4,max_col=5,min_row=1,max_row=n),titles_from_data=True); ch.set_categories(Reference(ws,min_col=1,min_row=28,max_row=n)); ch.x_axis.number_format='mmm-yy'; ch.y_axis.number_format='0%'; ch.x_axis.tickLblSkip=8
ws.add_chart(ch,'H3')
ch2=LineChart(); ch2.title='Credit-deposit ratio'; ch2.width=22; ch2.height=9; ch2.roundedCorners=False; ch2.legend.overlay=False; ch2.x_axis.delete=False; ch2.y_axis.delete=False
ch2.add_data(Reference(ws,min_col=6,min_row=1,max_row=n),titles_from_data=True); ch2.set_categories(Reference(ws,min_col=1,min_row=2,max_row=n)); ch2.x_axis.number_format='mmm-yy'; ch2.y_axis.number_format='0%'; ch2.y_axis.scaling.min=0.7; ch2.x_axis.tickLblSkip=10
ws.add_chart(ch2,'H27')
# FPI AUC
a=pd.read_csv(S+'nsdl_fpi_auc_totals.csv'); a['Month']=pd.to_datetime(a['month']); a=a.set_index('Month')
a=pd.DataFrame({'Equity AUC (Rs lakh cr)':a.equity_auc_cr/1e5,'Total AUC (Rs lakh cr)':a.total_auc_cr/1e5}).round(2)
sheet('8_FPI_AUC',a,'NSDL FPI AUC, all categories, month-end. Gaps: Jun-Nov-24 to Feb-25 etc. not downloaded (Apr-26 missing). Source: fpi.nsdl.in, user upload.',idx_fmt='mmm-yy',title='FPI assets under custody (Rs lakh cr)',pos='E2',kind='bar')
# liquidity
L=[json.loads(l) for l in open(LQ)]
d=pd.DataFrame({'Date':[pd.to_datetime(x['as_on']) for x in L],'Surplus (+)/Deficit (-), Rs lakh cr':[-x['net_liquidity_injected']/1e5 for x in L],'Durable liquidity, Rs lakh cr':[x['net_durable_liquidity']/1e5 for x in L]}).set_index('Date').round(2)
sheet('9_RBI_liquidity',d,'Net LAF/MMO position (surplus shown positive) and durable liquidity. Source: RBI money market operations via india-open-data (22-Jul to 16-Dec-2026).',title='Banking system liquidity (Rs lakh cr)',pos='E2')
# policy rates
ws=wb.create_sheet('10_Policy_rates'); ws.append(['Date','Fed funds upper (%)','RBI repo (%)'])
for c in ws[1]: c.font=H; c.fill=HF
for r in [('Jul-26',3.75,5.25),('Aug-26',3.75,5.25),('Sep-26',4.00,5.25),('Oct-26',4.00,5.50),('Nov-26',4.00,5.50),('Dec-26',4.25,6.00)]: ws.append(r)
ws['E1']='Fed upper bound: 16-Sep +25bp, 9-Dec +25bp. RBI: 7-Oct +25bp, 4-Dec +50bp. Source: FOMC / RBI statements.'
ch=LineChart(); ch.title='Policy rates (%)'; ch.width=18; ch.height=9; ch.roundedCorners=False; ch.legend.overlay=False; ch.x_axis.delete=False; ch.y_axis.delete=False
ch.add_data(Reference(ws,min_col=2,max_col=3,min_row=1,max_row=7),titles_from_data=True); ch.set_categories(Reference(ws,min_col=1,min_row=2,max_row=7)); ws.add_chart(ch,'E3')
# GDP bubble
ws=wb.create_sheet('0_GDP_size_growth'); ws.append(['Economy','Nominal GDP 2026 ($bn)','Real growth 2026 (%)','Bubble'])
for r in [('US',32642,2.3,32642),('China',21546,4.5,21546),('India',4060,7.0,4060),('Euro area (big-4 only, lower bound)',13812,1.1,13812)]: ws.append(r)
ws['F1']='IMF WEO Oct 2026 via CEOWorld. Euro area = DE+FR+IT+ES only (5471+3554+2702+2085); replace with full euro-area total.'
for c in ws[1]: c.font=H; c.fill=HF
ch=BubbleChart(); ch.title='GDP size vs growth, 2026'; ch.style=18; ch.width=18; ch.height=11; ch.roundedCorners=False; ch.legend.overlay=False; ch.x_axis.delete=False; ch.y_axis.delete=False
ch.x_axis.title='Nominal GDP ($bn)'; ch.y_axis.title='Real growth (%)'
for i in range(2,6):
    s=Series(values=Reference(ws,min_col=3,min_row=i),xvalues=Reference(ws,min_col=2,min_row=i),zvalues=Reference(ws,min_col=4,min_row=i),title=ws.cell(i,1).value); ch.series.append(s)
ws.add_chart(ch,'F3')
wb._sheets.insert(0,wb._sheets.pop(wb.sheetnames.index('0_GDP_size_growth')))
for w in wb: 
    for row in w.iter_rows():
        for c in row:
            if c.font.name!='Arial' : c.font=Font(name='Arial',size=10,bold=c.font.bold,color=c.font.color)
wb.save(OUT); print('ok')
