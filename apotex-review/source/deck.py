import sys, pandas as pd, numpy as np
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.chart.data import CategoryChartData, XyChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION, XL_TICK_LABEL_POSITION
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

XL=sys.argv[1]; OUT=sys.argv[2]
ART=sys.argv[3]
import os

x=pd.read_excel(XL,sheet_name=None)
rx=x['Rx']; dd=x['DrugDistribution']; ret=x['Returns']

NAVY=RGBColor(0x1B,0x36,0x4A); TEAL=RGBColor(0x0B,0x7F,0x78); GREY=RGBColor(0x5F,0x6B,0x76)
LIGHT=RGBColor(0xF5,0xF5,0xF0); RULE=RGBColor(0xD5,0xD8,0xD6); RED=RGBColor(0xC0,0x39,0x2B)
CA=RGBColor(0xE0,0x9F,0x3E); CB=RGBColor(0x9A,0xA8,0xB3); PALE=RGBColor(0xB9,0xD9,0xD6)
ORANGE=CA
SUP_COL={'Apotex':TEAL,'Competitor A':CA,'Competitor B':CB}
FONT='Arial'

prs=Presentation(); prs.slide_width=Inches(13.333); prs.slide_height=Inches(7.5)
BL=prs.slide_layouts[6]
W=13.333

def tb(sl,x,y,w,h,text,size=14,bold=False,color=NAVY,align=PP_ALIGN.LEFT,anchor=MSO_ANCHOR.TOP):
    s=sl.shapes.add_textbox(Inches(x),Inches(y),Inches(w),Inches(h)); tf=s.text_frame; tf.word_wrap=True
    tf.margin_left=tf.margin_right=tf.margin_top=tf.margin_bottom=0; tf.vertical_anchor=anchor
    lines=text if isinstance(text,list) else [text]
    for i,l in enumerate(lines):
        p=tf.paragraphs[0] if i==0 else tf.add_paragraph(); p.alignment=align
        runs=l if isinstance(l,list) else [(l,bold,color)]
        for r in runs:
            t,b,c=(r+(None,None))[:3] if isinstance(r,tuple) else (r,bold,color)
            run=p.add_run(); run.text=t; f=run.font; f.name=FONT; f.size=Pt(size); f.bold=bold if b is None else b; f.color.rgb=color if c is None else c
    return s

def para_spacing(shape,after=6):
    for p in shape.text_frame.paragraphs: p.space_after=Pt(after)

page=[0]
def nostyle(sh):
    st=sh._element.find('{http://schemas.openxmlformats.org/presentationml/2006/main}style')
    if st is not None: sh._element.remove(st)

def rule(sl,y):
    r_=sl.shapes.add_shape(MSO_SHAPE.RECTANGLE,Inches(0.6),Inches(y),Inches(W-1.2),Emu(9525)); r_.fill.solid(); r_.fill.fore_color.rgb=RULE; r_.line.fill.background(); nostyle(r_)

ICONS={'Executive summary':'search','Competition':'capsule','Geography':'pin','Product economics':'layers','Apotex performance':'trend','Distribution':'truck','Returns':'return','Recommendation':'bulb','Appendix':'clip'}
def icon_badge(sl,x,y,size,name,fill=TEAL):
    c=sl.shapes.add_shape(MSO_SHAPE.OVAL,Inches(x),Inches(y),Inches(size),Inches(size)); c.fill.solid(); c.fill.fore_color.rgb=fill; c.line.fill.background(); nostyle(c)
    pad=size*0.22
    sl.shapes.add_picture(os.path.join(ART,f'icon_{name}.png'),Inches(x+pad),Inches(y+pad),Inches(size-2*pad),Inches(size-2*pad))
def accent(sl):
    b=sl.shapes.add_shape(MSO_SHAPE.RECTANGLE,0,0,Inches(0.14),prs.slide_height); b.fill.solid(); b.fill.fore_color.rgb=TEAL; b.line.fill.background(); nostyle(b)
def card(sl,x,y,w,h,fill=RGBColor(0xFF,0xFF,0xFF)):
    c=sl.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,Inches(x),Inches(y),Inches(w),Inches(h)); c.adjustments[0]=0.06
    c.fill.solid(); c.fill.fore_color.rgb=fill; c.line.color.rgb=RGBColor(0xE2,0xE5,0xE2); c.line.width=Pt(0.75); nostyle(c); return c

def chart_in_card(sl,typ,x,y,w,h,data):
    card(sl,x/914400-0.05+0.0,y/914400-0.05,w/914400+0.1,h/914400+0.1)
    return sl.shapes.add_chart(typ,x,y,w,h,data)

def base(kicker,title,sub=None):
    sl=prs.slides.add_slide(BL); page[0]+=1
    bg=sl.background.fill; bg.solid(); bg.fore_color.rgb=LIGHT
    accent(sl)
    if kicker in ICONS: icon_badge(sl,W-1.32,0.42,0.72,ICONS[kicker])
    tb(sl,0.6,0.45,11,0.3,kicker.upper(),12,True,TEAL)
    tb(sl,0.6,0.8,11.3,0.8,title,28,True,NAVY)
    if sub: tb(sl,0.6,1.55,12.1,0.4,sub,14,False,GREY)
    rule(sl,6.85)
    tb(sl,0.6,6.98,8,0.3,'BUS4066  /  Group 3  /  Apotex sales review',10,False,GREY)
    tb(sl,W-1.6,6.98,1,0.3,str(page[0]),10,False,GREY,PP_ALIGN.RIGHT)
    return sl

def style_chart(ch,legend=True,size=11):
    ch.font.name=FONT; ch.font.size=Pt(size); ch.font.color.rgb=GREY
    ch.has_legend=legend
    ch.has_title=False
    if legend:
        ch.legend.position=XL_LEGEND_POSITION.TOP; ch.legend.include_in_layout=False; ch.legend.font.size=Pt(size)

def clean_axes(ch,val_fmt=None,gridlines=False,hide_val=False):
    ca=ch.category_axis; va=ch.value_axis
    ca.format.line.color.rgb=RULE; ca.has_major_gridlines=False
    va.has_major_gridlines=gridlines
    if gridlines: va.major_gridlines.format.line.color.rgb=RGBColor(0xE4,0xE6,0xE4)
    va.format.line.fill.background()
    if val_fmt: va.tick_labels.number_format=val_fmt; va.tick_labels.number_format_is_linked=False
    if hide_val: va.visible=False
    va.tick_labels.font.size=Pt(10); ca.tick_labels.font.size=Pt(11)

def note(sl,text,y=6.35):
    tb(sl,0.6,y,12.1,0.4,text,10.5,False,GREY)

def callout(sl,x,y,w,big,small,bigcolor=TEAL,h=1.3):
    tb(sl,x,y,w,0.7,big,34,True,bigcolor)
    tb(sl,x,y+0.72,w,h-0.7,small,13,False,NAVY)

# ---------- numbers ----------
tot=rx['Rx Dollars'].sum()
sup=rx.groupby('Drug Supplier')['Rx Dollars'].sum(); share=sup/tot
first=dd.groupby('Order ID').agg(od=('Order Date','min'),cost=('Distribution Costs','sum'),meth=('Distribution Method','first'))
m=rx.merge(first[['od']],on='Order ID'); m['fy']=np.where(m.od.dt.month>=3,m.od.dt.year,m.od.dt.year-1)
fy=m.pivot_table(index='fy',columns='Drug Supplier',values='Rx Dollars',aggfunc='sum')
fyl={2012:'FY2012-13',2013:'FY2013-14',2014:'FY2014-15',2015:'FY2015-16'}
growth=fy.pct_change()*100
fyshare=fy.div(fy.sum(axis=1),axis=0)*100
reg=rx.groupby('Dispensed Region')['Rx Dollars'].sum().sort_values(ascending=False)
regap=rx[rx['Drug Supplier']=='Apotex'].groupby('Dispensed Region')['Rx Dollars'].sum()/reg*100
seg=rx.groupby('Market Segment')[['Rx Dollars','Rx Profit']].sum()
form=rx.groupby('Drug Dosage Form')[['Rx Dollars','Rx Profit']].sum().sort_values('Rx Dollars',ascending=False)
o=rx.groupby('Order ID')['Rx Dollars'].sum().to_frame('s').join(first)
r=o.s.corr(o.cost); rlog=np.log1p(o.s).corr(np.log1p(o.cost))
meth=o.groupby('meth').agg(n=('s','size'),cost=('cost','mean'),sales=('s','mean'))
rr=rx.merge(ret,on='Order ID',how='left'); rr['ret']=rr.Status.notna()
retrate=rr.groupby('Drug Supplier').apply(lambda d:d[d.ret]['Rx Dollars'].sum()/d['Rx Dollars'].sum()*100, include_groups=False)
retreason=rr[rr.ret].groupby('Reason')['Rx Dollars'].sum().sort_values()
retall=rr[rr.ret]['Rx Dollars'].sum()
south=rx[rx['Dispensed Region']=='South']; s_ap=south[south['Drug Supplier']=='Apotex']['Rx Dollars'].sum(); s_tot=south['Rx Dollars'].sum()
uplift=s_tot*share['Apotex']-s_ap
g=rx[rx['Drug Name']=='Glucophage']; gs=g[g['Dispensed Region']=='South']
ap=rx[rx['Drug Supplier']=='Apotex']
M=lambda v:f'${v/1e6:.2f}M'; K=lambda v:f'${v/1e3:,.0f}K'

# ---------- 1 title ----------
sl=prs.slides.add_slide(BL); page[0]+=1
bg=sl.background.fill; bg.solid(); bg.fore_color.rgb=LIGHT
sl.shapes.add_picture(os.path.join(ART,'hero_title.png'),Inches(7.35),0,Inches(W-7.35),prs.slide_height)
accent(sl)
tb(sl,0.7,0.75,6.3,0.3,'BUS4066  •  GROUP 3  •  APOTEX SALES REVIEW',12,True,TEAL)
tb(sl,0.7,1.2,6.3,1.6,'Where should Apotex add inventory?',40,True,NAVY)
tb(sl,0.7,2.85,6.2,0.6,'Prescription sales, profit and distribution performance, March 2012 to February 2016',15,False,GREY)
for i,(big,small,c) in enumerate([(M(tot),'Total market sales',NAVY),(f"{share['Apotex']*100:.1f}%",'Apotex market share',TEAL),(f"+{growth.loc[2015,'Apotex']:.1f}%",'Apotex growth, FY2015-16',TEAL)]):
    card(sl,0.7+i*2.1,3.9,1.95,1.35)
    tb(sl,0.85+i*2.1,4.05,1.7,0.6,big,24,True,c); tb(sl,0.85+i*2.1,4.65,1.7,0.5,small,11,False,GREY)
rule_=sl.shapes.add_shape(MSO_SHAPE.RECTANGLE,Inches(0.7),Inches(5.85),Inches(0.6),Emu(28575)); rule_.fill.solid(); rule_.fill.fore_color.rgb=TEAL; rule_.line.fill.background(); nostyle(rule_)
tb(sl,0.7,6.0,6.4,0.4,'Tewodros Gebru   •   Eli Jorayev   •   Baindu Kemokai',14,False,NAVY)

# ---------- 2 exec summary ----------
sl=base('Executive summary','Apotex leads, but the South and Human-Rx hold it back')
rows=[('Market share',f"Apotex holds {share['Apotex']*100:.1f}% of Rx Dollars and leads 4 of the 5 largest drugs. Competitor B leads Glucophage."),
('Geography',f"The South is the largest region ({M(reg['South'])}, {reg['South']/tot*100:.1f}%) yet Apotex's share there is lowest ({regap['South']:.1f}%)."),
('Segment and form',f"Human-Rx is {seg.loc['Human - Rx','Rx Dollars']/tot*100:.0f}% of sales but {seg.loc['Human - Rx','Rx Profit']/seg['Rx Profit'].sum()*100:.0f}% of profit. Spray and Injectable forms lose money."),
('Growth',f"Apotex sales fell {abs(growth.loc[2013,'Apotex']):.1f}% in FY2013-14, then grew {growth.loc[2015,'Apotex']:.1f}% in FY2015-16, faster than both competitors."),
('Distribution',f"Order value and distribution cost move together moderately (r = {r:.2f}). Distribution method matters more than order size."),
('Recommendation',f"Grow Apotex share in the South, piloting Glucophage first, and fix Spray pricing before adding Spray inventory.")]
icons=['capsule','pin','layers','trend','truck','bulb']
for i,((k,v),ic) in enumerate(zip(rows,icons)):
    cx=0.6+(i%3)*4.1; cy=1.75+(i//3)*2.5
    last=(k=='Recommendation')
    card(sl,cx,cy,3.9,2.3,NAVY if last else RGBColor(0xFF,0xFF,0xFF))
    icon_badge(sl,cx+0.25,cy+0.25,0.6,ic,ORANGE if last else TEAL)
    tb(sl,cx+1.0,cy+0.38,2.7,0.4,k,15,True,RGBColor(0xFF,0xFF,0xFF) if last else TEAL)
    tb(sl,cx+0.25,cy+1.0,3.45,1.25,v,12.5,False,RGBColor(0xFF,0xFF,0xFF) if last else NAVY)

# ---------- 3 market share ----------
sl=base('Competition','Apotex leads 4 of the 5 largest drugs','Glucophage is the exception, led by Competitor B. Share = supplier Rx Dollars ÷ total Rx Dollars for that drug.')
top=rx.pivot_table(index='Drug Name',columns='Drug Supplier',values='Rx Dollars',aggfunc='sum',fill_value=0)
top['tot']=top.sum(axis=1); top=top.sort_values('tot',ascending=False).head(5)
cd=CategoryChartData(); cats=['All drugs']+[f'{d}  ({K(t)})' for d,t in zip(top.index,top.tot)]
cd.categories=list(reversed(cats))
for s_ in ['Apotex','Competitor A','Competitor B']:
    vals=[share[s_]]+list(top[s_]/top.tot)
    cd.add_series(s_,list(reversed(vals)))
gf=chart_in_card(sl,XL_CHART_TYPE.BAR_STACKED_100,Inches(0.5),Inches(2.05),Inches(12.3),Inches(4.2),cd); ch=gf.chart
style_chart(ch); clean_axes(ch,'0%',hide_val=True)
ch.plots[0].gap_width=45; ch.plots[0].overlap=100
for s_ in ch.series:
    s_.format.fill.solid(); s_.format.fill.fore_color.rgb=SUP_COL[s_.name]
    s_.data_labels.show_value=True; s_.data_labels.number_format='0%;;;'; s_.data_labels.number_format_is_linked=False
    s_.data_labels.font.size=Pt(11); s_.data_labels.font.color.rgb=RGBColor(0xFF,0xFF,0xFF) if s_.name=='Apotex' else NAVY
note(sl,f"Data covers {rx['Drug Name'].nunique():,} drugs. The workbook's full drug-level view lets users filter to any drug.")

# ---------- 4 geography ----------
sl=base('Geography','The South is the largest market, but Apotex\'s weakest region','Total market sales by state and region (all suppliers), with Apotex\'s share of each region.')
TILES={'ME':(11,0),'WI':(6,1),'VT':(10,1),'NH':(11,1),'WA':(1,2),'ID':(2,2),'MT':(3,2),'ND':(4,2),'MN':(5,2),'IL':(6,2),'MI':(7,2),'NY':(9,2),'MA':(10,2),
'OR':(1,3),'NV':(2,3),'WY':(3,3),'SD':(4,3),'IA':(5,3),'IN':(6,3),'OH':(7,3),'PA':(8,3),'NJ':(9,3),'CT':(10,3),'RI':(11,3),
'CA':(1,4),'UT':(2,4),'CO':(3,4),'NE':(4,4),'MO':(5,4),'KY':(6,4),'WV':(7,4),'VA':(8,4),'MD':(9,4),'DE':(10,4),
'AZ':(2,5),'NM':(3,5),'KS':(4,5),'AR':(5,5),'TN':(6,5),'NC':(7,5),'SC':(8,5),'OK':(4,6),'LA':(5,6),'MS':(6,6),'AL':(7,6),'GA':(8,6),'TX':(4,7),'FL':(9,7)}
AB={'Alabama':'AL','Arizona':'AZ','California':'CA','Colorado':'CO','Connecticut':'CT','Delaware':'DE','Florida':'FL','Georgia':'GA','Idaho':'ID','Illinois':'IL','Maryland':'MD','Massachusetts':'MA','Michigan':'MI','Nebraska':'NE','New Jersey':'NJ','New Mexico':'NM','New York':'NY','North Carolina':'NC','Ohio':'OH','South Carolina':'SC','Texas':'TX','Utah':'UT','Virginia':'VA','Washington':'WA','Wisconsin':'WI'}
REGC={'South':TEAL,'West':RGBColor(0x4F,0x7C,0xA3),'Central':RGBColor(0x8A,0x9B,0xA8),'East':ORANGE}
st=rx.groupby(['Dispensed State','Dispensed Region'])['Rx Dollars'].sum().reset_index()
data={AB[r['Dispensed State']]:(r['Dispensed Region'],r['Rx Dollars']) for _,r in st.iterrows()}
T=0.47; G=0.05; ox,oy=0.75,2.1
for abv,(cx_,cy_) in TILES.items():
    x_=ox+cx_*(T+G); y_=oy+cy_*(T+G)
    t=sl.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,Inches(x_),Inches(y_),Inches(T),Inches(T)); t.adjustments[0]=0.12; nostyle(t)
    if abv in data:
        rg,v=data[abv]; t.fill.solid(); t.fill.fore_color.rgb=REGC[rg]; t.line.fill.background(); fc=RGBColor(0xFF,0xFF,0xFF)
        tf=t.text_frame; tf.margin_left=tf.margin_right=tf.margin_top=tf.margin_bottom=0
        p_=tf.paragraphs[0]; p_.alignment=PP_ALIGN.CENTER; r_=p_.add_run(); r_.text=abv; r_.font.size=Pt(9); r_.font.bold=True; r_.font.name=FONT; r_.font.color.rgb=fc
        p_=tf.add_paragraph(); p_.alignment=PP_ALIGN.CENTER; r_=p_.add_run(); r_.text=f'{v/1e3:.0f}K'; r_.font.size=Pt(6.5); r_.font.name=FONT; r_.font.color.rgb=fc
    else:
        t.fill.solid(); t.fill.fore_color.rgb=RGBColor(0xEA,0xEC,0xE9); t.line.fill.background()
        tf=t.text_frame; p_=tf.paragraphs[0]; p_.alignment=PP_ALIGN.CENTER; r_=p_.add_run(); r_.text=abv; r_.font.size=Pt(8); r_.font.name=FONT; r_.font.color.rgb=RGBColor(0xB5,0xBC,0xC2)
# right panel: region cards
px=8.35; py=2.05
tb(sl,px,py,4.4,0.3,'Region sales  |  Apotex share',12,True,TEAL)
mx=reg.max()
for i,rg in enumerate(reg.index):
    yy=py+0.45+i*0.78
    sw=sl.shapes.add_shape(MSO_SHAPE.OVAL,Inches(px),Inches(yy+0.08),Inches(0.18),Inches(0.18)); sw.fill.solid(); sw.fill.fore_color.rgb=REGC[rg]; sw.line.fill.background(); nostyle(sw)
    tb(sl,px+0.3,yy,1.3,0.35,rg,14,True,NAVY)
    tb(sl,px+1.6,yy,1.4,0.35,M(reg[rg]),14,False,NAVY)
    tb(sl,px+3.0,yy,1.2,0.35,f'{regap[rg]:.1f}%',14,True,RED if rg=='South' else NAVY,PP_ALIGN.RIGHT)
    bar=sl.shapes.add_shape(MSO_SHAPE.RECTANGLE,Inches(px+0.3),Inches(yy+0.42),Inches(3.9*reg[rg]/mx),Inches(0.08)); bar.fill.solid(); bar.fill.fore_color.rgb=REGC[rg]; bar.line.fill.background(); nostyle(bar)
c_=card(sl,px,5.45,4.4,0.92,NAVY)
tb(sl,px+0.2,5.55,4.0,0.85,f"Matching Apotex's company-wide share ({share['Apotex']*100:.1f}%) in the South is worth about {K(uplift)} in sales.",12.5,False,RGBColor(0xFF,0xFF,0xFF))
note(sl,"Tile map: each square is one state; the 25 states in the dataset are coloured by region and labelled with total sales.",6.42)

# ---------- 5 segment ----------
sl=base('Product economics','Human-Rx brings a third of sales but only a tenth of profit','Total market sales and profit by market segment, all suppliers.')
cd=CategoryChartData(); order=['Animal','Human - OTC','Human - Rx']; cd.categories=order
cd.add_series('Sales',[seg.loc[s,'Rx Dollars'] for s in order]); cd.add_series('Profit',[seg.loc[s,'Rx Profit'] for s in order])
gf=chart_in_card(sl,XL_CHART_TYPE.COLUMN_CLUSTERED,Inches(0.5),Inches(2.05),Inches(7.8),Inches(4.2),cd); ch=gf.chart
style_chart(ch); clean_axes(ch,'$#,##0.0,,"M"',True); ch.plots[0].gap_width=70; ch.plots[0].overlap=-5
for s_,c in zip(ch.series,[TEAL,NAVY]):
    s_.format.fill.solid(); s_.format.fill.fore_color.rgb=c; s_.data_labels.show_value=True; s_.data_labels.number_format='$#,##0.00,,"M"'; s_.data_labels.number_format_is_linked=False; s_.data_labels.position=XL_LABEL_POSITION.OUTSIDE_END; s_.data_labels.font.size=Pt(11); s_.data_labels.font.color.rgb=NAVY
tb(sl,8.7,2.15,4,0.3,'Profit margin',12,True,TEAL); yy=2.6
for s in order:
    mg=seg.loc[s,'Rx Profit']/seg.loc[s,'Rx Dollars']*100
    tb(sl,8.7,yy,2.4,0.4,s,15,False,NAVY); tb(sl,11.0,yy,1.2,0.4,f'{mg:.1f}%',15,True,RED if mg<5 else NAVY,PP_ALIGN.RIGHT); yy+=0.5
tb(sl,8.7,4.4,4.1,1.6,f"Apotex follows the same pattern: its Human-Rx margin is {ap[ap['Market Segment']=='Human - Rx']['Rx Profit'].sum()/ap[ap['Market Segment']=='Human - Rx']['Rx Dollars'].sum()*100:.1f}%, against {ap[ap['Market Segment']=='Animal']['Rx Profit'].sum()/ap[ap['Market Segment']=='Animal']['Rx Dollars'].sum()*100:.1f}% in Animal.",13,False,NAVY)

# ---------- 6 dosage form ----------
sl=base('Product economics','Spray is the third-largest form by sales, yet it loses money','Total market profit for the ten largest dosage forms by sales. Each form belongs to a single segment.')
f10=form.head(10)
segof=rx.groupby('Drug Dosage Form')['Market Segment'].first()
cd=CategoryChartData(); cd.categories=[f"{f}  ({segof[f].replace('Human - ','')}, {M(f10.loc[f,'Rx Dollars'])} sales)" for f in reversed(f10.index)]
cd.add_series('Profit',list(reversed(f10['Rx Profit'].values)))
gf=chart_in_card(sl,XL_CHART_TYPE.BAR_CLUSTERED,Inches(0.5),Inches(2.05),Inches(9.2),Inches(4.25),cd); ch=gf.chart
style_chart(ch,False,10); clean_axes(ch,'$#,##0,"K"',True); ch.plots[0].gap_width=45
ch.category_axis.tick_label_position=XL_TICK_LABEL_POSITION.LOW
s_=ch.series[0]; s_.invert_if_negative=False; s_.format.fill.solid(); s_.format.fill.fore_color.rgb=TEAL
for i,v in enumerate(reversed(f10['Rx Profit'].values)):
    if v<0:
        p=s_.points[i]; p.format.fill.solid(); p.format.fill.fore_color.rgb=RED
s_.data_labels.show_value=True; s_.data_labels.number_format='$#,##0,"K";-$#,##0,"K"'; s_.data_labels.number_format_is_linked=False; s_.data_labels.font.size=Pt(10); s_.data_labels.font.color.rgb=NAVY; s_.data_labels.position=XL_LABEL_POSITION.OUTSIDE_END
callout(sl,10.0,2.3,2.9,f"−{K(-form.loc['Spray','Rx Profit'])}",f"Spray loss on {M(form.loc['Spray','Rx Dollars'])} of sales. Injectable also loses {K(-form.loc['Injectable','Rx Profit'])}.",RED,2.0)
tb(sl,10.0,4.6,2.9,1.6,f"Apotex accounts for {K(-ap[ap['Drug Dosage Form']=='Spray']['Rx Profit'].sum())} of the Spray loss.",13,False,NAVY)

# ---------- 7 growth ----------
sl=base('Apotex performance','Apotex sales grew 11.7% in FY2015-16, beating both rivals','Fiscal years run March to February to match the order dates (March 2012 to February 2016).')
cd=CategoryChartData(); cd.categories=[fyl[y] for y in fy.index]; cd.add_series('Apotex sales',list(fy['Apotex']))
gf=chart_in_card(sl,XL_CHART_TYPE.COLUMN_CLUSTERED,Inches(0.5),Inches(2.05),Inches(7.4),Inches(4.2),cd); ch=gf.chart
style_chart(ch,False); clean_axes(ch,'$#,##0.0,,"M"',True); ch.plots[0].gap_width=60
s_=ch.series[0]; s_.format.fill.solid(); s_.format.fill.fore_color.rgb=TEAL
s_.data_labels.show_value=True; s_.data_labels.number_format='$#,##0.00,,"M"'; s_.data_labels.number_format_is_linked=False; s_.data_labels.position=XL_LABEL_POSITION.OUTSIDE_END; s_.data_labels.font.size=Pt(12); s_.data_labels.font.color.rgb=NAVY
# yoy table
tb(sl,8.3,2.15,4.6,0.3,'Year-on-year growth',12,True,TEAL)
hdr=['','Apotex','Comp. A','Comp. B']; xs=[8.3,10.0,11.0,12.0]
for h_,xx in zip(hdr,xs): tb(sl,xx,2.55,1.0,0.3,h_,11,True,GREY,PP_ALIGN.RIGHT if h_ else PP_ALIGN.LEFT)
yy=2.95
for y in [2013,2014,2015]:
    tb(sl,8.3,yy,1.7,0.35,fyl[y],13,False,NAVY)
    for s__,xx in zip(['Apotex','Competitor A','Competitor B'],xs[1:]):
        v=growth.loc[y,s__]; tb(sl,xx,yy,1.0,0.35,f'{v:+.1f}%',13,s__=='Apotex',RED if v<0 else NAVY,PP_ALIGN.RIGHT)
    yy+=0.45
tb(sl,8.3,4.55,4.6,1.6,f"Apotex's market share fell to {fyshare.loc[2013,'Apotex']:.1f}% in FY2013-14 and rebuilt to {fyshare.loc[2015,'Apotex']:.1f}% by FY2015-16. The FY2012-13 level ({M(fy.loc[2012,'Apotex'])}) has not yet been recovered.",13,False,NAVY)

# ---------- 8 distribution ----------
sl=base('Distribution','Bigger orders cost more to ship, but only moderately',f"{len(o):,} orders. Rx Dollars and distribution costs are each summed per order before comparing.")
xy=XyChartData(); se=xy.add_series('Orders')
for a,b in zip(o.s,o.cost): se.add_data_point(a,b)
gf=chart_in_card(sl,XL_CHART_TYPE.XY_SCATTER,Inches(0.5),Inches(2.0),Inches(7.6),Inches(4.3),xy); ch=gf.chart
style_chart(ch,False,10)
va=ch.value_axis; va.has_major_gridlines=True; va.major_gridlines.format.line.color.rgb=RGBColor(0xE4,0xE6,0xE4); va.tick_labels.number_format='$#,##0'; va.tick_labels.number_format_is_linked=False
va.has_title=True; va.axis_title.text_frame.text='Distribution cost per order'; va.axis_title.text_frame.paragraphs[0].runs[0].font.size=Pt(10)
ca=ch.category_axis; ca.maximum_scale=100000; ca.tick_labels.number_format='$#,##0,"K"'; ca.tick_labels.number_format_is_linked=False; ca.has_major_gridlines=False
ca.has_title=True; ca.axis_title.text_frame.text='Order sales (Rx Dollars)'; ca.axis_title.text_frame.paragraphs[0].runs[0].font.size=Pt(10)
s_=ch.series[0]; s_.format.line.fill.background(); s_.marker.style=8; s_.marker.size=3; s_.marker.format.fill.solid(); s_.marker.format.fill.fore_color.rgb=TEAL; s_.marker.format.line.fill.background()
callout(sl,8.5,2.1,4.3,f'r = {r:.2f}','Pearson correlation: a moderate positive relationship.',TEAL,1.2)
tb(sl,8.5,3.55,4.3,0.3,'Average cost per order by method',12,True,TEAL); yy=3.95
for mt in meth.sort_values('cost',ascending=False).index:
    tb(sl,8.5,yy,2.6,0.35,mt,13,False,NAVY); tb(sl,11.0,yy,1.4,0.35,f"${meth.loc[mt,'cost']:.2f}",13,True,NAVY,PP_ALIGN.RIGHT); yy+=0.4
tb(sl,8.5,5.3,4.3,0.9,f"Distribution costs total {K(dd['Distribution Costs'].sum())}, only {dd['Distribution Costs'].sum()/tot*100:.1f}% of sales.",13,False,NAVY)

# ---------- 9 returns ----------
sl=base('Returns','11% of sales are returned, led by payment problems',f"Rx Dollars on orders flagged in the Returns table: {M(retall)} of {M(tot)}.")
cd=CategoryChartData(); cd.categories=[c.replace('Returned due to ','') for c in retreason.index]; cd.add_series('Returned sales',list(retreason.values))
gf=chart_in_card(sl,XL_CHART_TYPE.BAR_CLUSTERED,Inches(0.5),Inches(2.1),Inches(7.4),Inches(3.9),cd); ch=gf.chart
style_chart(ch,False); clean_axes(ch,None,hide_val=True); ch.plots[0].gap_width=55
s_=ch.series[0]; s_.format.fill.solid(); s_.format.fill.fore_color.rgb=NAVY
s_.data_labels.show_value=True; s_.data_labels.number_format='$#,##0,"K"'; s_.data_labels.number_format_is_linked=False; s_.data_labels.position=XL_LABEL_POSITION.OUTSIDE_END; s_.data_labels.font.size=Pt(12); s_.data_labels.font.color.rgb=NAVY
tb(sl,8.3,2.15,4.5,0.3,'Share of sales returned',12,True,TEAL); yy=2.6
for s__ in ['Apotex','Competitor A','Competitor B']:
    tb(sl,8.3,yy,2.6,0.4,s__,15,False,NAVY); tb(sl,10.9,yy,1.3,0.4,f'{retrate[s__]:.1f}%',15,True,TEAL if s__=='Apotex' else NAVY,PP_ALIGN.RIGHT); yy+=0.5
tb(sl,8.3,4.3,4.5,1.6,"Apotex has the lowest return rate. Clearer payment terms and order checks would protect any new inventory placed with pharmacies.",13,False,NAVY)

# ---------- 10 recommendation ----------
sl=base('Recommendation','Grow share in the South, starting with Glucophage')
acts=[('1','Prioritise the South',f"Largest region ({M(s_tot)}) and Apotex's lowest share ({s_ap/s_tot*100:.1f}%). Matching the company average adds about {K(uplift)}."),
('2','Pilot Glucophage there',f"The South is {gs['Rx Dollars'].sum()/g['Rx Dollars'].sum()*100:.0f}% of Glucophage sales and Competitor B leads ({gs[gs['Drug Supplier']=='Competitor B']['Rx Dollars'].sum()/gs['Rx Dollars'].sum()*100:.0f}% vs Apotex {gs[gs['Drug Supplier']=='Apotex']['Rx Dollars'].sum()/gs['Rx Dollars'].sum()*100:.0f}%). Only {gs['Order ID'].nunique()} South orders, so test before scaling."),
('3','Hold Spray inventory',f"Review Spray pricing and cost first; added Spray stock would add to a {K(-form.loc['Spray','Rx Profit'])} loss."),
('4','Measure the pilot',"Track weekly units, Apotex share, profit and returns by pharmacy against a South control group.")]
sl.shapes.add_picture(os.path.join(ART,'hero_strip.png'),Inches(0.14),Inches(5.62),Inches(W-0.14),Inches((W-0.14)*240/2640))
icons=['target','capsule','hold','chart']
for i,((n,h_,t),ic) in enumerate(zip(acts,icons)):
    cx=0.6+(i%2)*6.15; cy=1.6+(i//2)*1.95
    card(sl,cx,cy,5.95,1.78)
    icon_badge(sl,cx+0.25,cy+0.28,0.7,ic,TEAL if i<2 else (ORANGE if i==2 else NAVY))
    tb(sl,cx+1.15,cy+0.25,4.6,0.4,f'{n}.  {h_}',16,True,NAVY)
    tb(sl,cx+1.15,cy+0.68,4.6,1.05,t,12,False,NAVY)

# ---------- 11 method ----------
sl=base('Appendix','Method and data notes')
notes=["Source: Apotex Sales Data workbook. Rx (8,399 order lines), DrugDistribution (8,037 shipments), Returns (572 orders), Sales Managers.",
"Sales = Rx Dollars. Market share = supplier Rx Dollars ÷ total Rx Dollars for the same drug or region.",
"Order dates come from DrugDistribution. Each order has one order date, so dates are linked to Rx lines by Order ID.",
"Fiscal year runs March to February because data starts on 1 March 2012 and ends on 29 February 2016; calendar years would leave 2012 and 2016 incomplete.",
"Distribution costs are summed per order before joining to sales, which avoids double-counting orders with several shipments.",
"Correlation is Pearson r across 5,496 orders. Distribution cost is under 1% of sales, so it is a minor driver of profit.",
"Tableau Public link: [add link before submission]"]
card(sl,0.6,1.7,12.1,4.85)
bx=tb(sl,0.9,1.95,11.5,4.4,[[('•  '+n_,False,NAVY)] for n_ in notes],14); para_spacing(bx,10)

sl=prs.slides.add_slide(BL); page[0]+=1
bg=sl.background.fill; bg.solid(); bg.fore_color.rgb=LIGHT
sl.shapes.add_picture(os.path.join(ART,'hero_end.png'),Inches(7.35),0,Inches(W-7.35),prs.slide_height)
accent(sl)
tb(sl,0.7,2.2,6.3,0.4,'THANK YOU',13,True,TEAL)
tb(sl,0.7,2.65,6.3,1.0,'Questions?',44,True,NAVY)
tb(sl,0.7,3.75,6.2,0.9,'Grow Apotex share in the South, pilot Glucophage first, and fix Spray pricing before adding stock.',16,False,GREY)
tb(sl,0.7,6.0,6.4,0.4,'Tewodros Gebru   •   Eli Jorayev   •   Baindu Kemokai',14,False,NAVY)
prs.save(OUT)
print('ok', page[0])
