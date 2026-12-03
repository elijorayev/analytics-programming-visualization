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

TILES={'ME':(11,0),'WI':(6,1),'VT':(10,1),'NH':(11,1),'WA':(1,2),'ID':(2,2),'MT':(3,2),'ND':(4,2),'MN':(5,2),'IL':(6,2),'MI':(7,2),'NY':(9,2),'MA':(10,2),
'OR':(1,3),'NV':(2,3),'WY':(3,3),'SD':(4,3),'IA':(5,3),'IN':(6,3),'OH':(7,3),'PA':(8,3),'NJ':(9,3),'CT':(10,3),'RI':(11,3),
'CA':(1,4),'UT':(2,4),'CO':(3,4),'NE':(4,4),'MO':(5,4),'KY':(6,4),'WV':(7,4),'VA':(8,4),'MD':(9,4),'DE':(10,4),
'AZ':(2,5),'NM':(3,5),'KS':(4,5),'AR':(5,5),'TN':(6,5),'NC':(7,5),'SC':(8,5),'OK':(4,6),'LA':(5,6),'MS':(6,6),'AL':(7,6),'GA':(8,6),'TX':(4,7),'FL':(9,7)}
AB={'Alabama':'AL','Arizona':'AZ','California':'CA','Colorado':'CO','Connecticut':'CT','Delaware':'DE','Florida':'FL','Georgia':'GA','Idaho':'ID','Illinois':'IL','Maryland':'MD','Massachusetts':'MA','Michigan':'MI','Nebraska':'NE','New Jersey':'NJ','New Mexico':'NM','New York':'NY','North Carolina':'NC','Ohio':'OH','South Carolina':'SC','Texas':'TX','Utah':'UT','Virginia':'VA','Washington':'WA','Wisconsin':'WI'}

# ================= v3: deck rebuilt to follow the Tableau workbook =================
from lxml import etree
from pptx.oxml.ns import qn
WHITE=RGBColor(0xFF,0xFF,0xFF)
FYL=lambda y:f'FY{y+1}'          # Tableau labels a March-start fiscal year by its END year
fy_lab=[FYL(y) for y in fy.index]

def base2(kicker,title,sub=None,icon=None,sheet=None,notes=None):
    sl=prs.slides.add_slide(BL); page[0]+=1
    bg=sl.background.fill; bg.solid(); bg.fore_color.rgb=LIGHT
    accent(sl)
    if icon: icon_badge(sl,W-1.32,0.42,0.72,icon)
    tb(sl,0.6,0.45,11,0.3,kicker.upper(),12,True,TEAL)
    tb(sl,0.6,0.8,11.3,0.8,title,28,True,NAVY)
    if sub: tb(sl,0.6,1.55,12.1,0.4,sub,14,False,GREY)
    rule(sl,6.85)
    tb(sl,0.6,6.98,5,0.3,'BUS4066  /  Group 3  /  Apotex sales review',10,False,GREY)
    if sheet: tb(sl,5.2,6.98,6.5,0.3,[[('Tableau sheet:  ',True,TEAL),(sheet,False,GREY)]],10,False,GREY,PP_ALIGN.RIGHT)
    tb(sl,W-1.6,6.98,1,0.3,str(page[0]),10,False,GREY,PP_ALIGN.RIGHT)
    if notes: sl.notes_slide.notes_text_frame.text=notes
    return sl

def labels(s_,fmt,size=11,color=NAVY,pos=None):
    d=s_.data_labels; d.show_value=True; d.number_format=fmt; d.number_format_is_linked=False
    d.font.size=Pt(size); d.font.color.rgb=color
    if pos is not None: d.position=pos

# ---- shared datasets ----
top=rx.pivot_table(index='Drug Name',columns='Drug Supplier',values='Rx Dollars',aggfunc='sum',fill_value=0)
top['tot']=top.sum(axis=1); top=top.sort_values('tot',ascending=False).head(5)
regsup=rx.pivot_table(index='Dispensed Region',columns='Drug Supplier',values='Rx Dollars',aggfunc='sum')
regsup=regsup.loc[['West','South','East','Central']]
st_tot=rx.groupby('Dispensed State')['Rx Dollars'].sum()
seg_m=(seg['Rx Profit']/seg['Rx Dollars']*100)
greg=g.groupby('Dispensed Region')['Rx Dollars'].sum().sort_values(ascending=False)
gsup=gs.groupby('Drug Supplier')['Rx Dollars'].sum()/gs['Rx Dollars'].sum()*100

def top5_chart(sl,x,y,w,h,size=11,legend=True):
    cd=CategoryChartData(); cd.categories=list(reversed(list(top.index)))
    for s_ in ['Apotex','Competitor A','Competitor B']:
        cd.add_series(s_,list(reversed(list(top[s_]/top.tot))))
    ch=sl.shapes.add_chart(XL_CHART_TYPE.BAR_STACKED_100,x,y,w,h,cd).chart
    style_chart(ch,legend,size); clean_axes(ch,'0%',hide_val=True)
    ch.category_axis.tick_labels.font.size=Pt(size)
    ch.plots[0].gap_width=45; ch.plots[0].overlap=100
    for s_ in ch.series:
        s_.format.fill.solid(); s_.format.fill.fore_color.rgb=SUP_COL[s_.name]
        labels(s_,'0.0%;;;',size-1,WHITE if s_.name=='Apotex' else NAVY)
    return ch

def region_chart(sl,x,y,w,h,size=11,legend=True):
    cd=CategoryChartData(); cd.categories=list(reversed(list(regsup.index)))
    for s_ in ['Apotex','Competitor A','Competitor B']:
        cd.add_series(s_,list(reversed(list(regsup[s_]))))
    ch=sl.shapes.add_chart(XL_CHART_TYPE.BAR_STACKED,x,y,w,h,cd).chart
    style_chart(ch,legend,size); clean_axes(ch,'$#,##0.0,,"M"',True)
    ch.category_axis.tick_labels.font.size=Pt(size)
    ch.plots[0].gap_width=45; ch.plots[0].overlap=100
    for s_ in ch.series:
        s_.format.fill.solid(); s_.format.fill.fore_color.rgb=SUP_COL[s_.name]
    # label each segment with its share of the region (matches Share of Region Sales)
    for s_ in ch.series:
        vals=list(reversed(list(regsup[s_.name]/regsup.sum(axis=1)*100)))
        for i,v in enumerate(vals):
            tf=s_.points[i].data_label.text_frame; tf.text=f'{v:.1f}%'
            r_=tf.paragraphs[0].runs[0]; r_.font.size=Pt(size-1); r_.font.color.rgb=WHITE if s_.name=='Apotex' else NAVY
    return ch

def fy_chart(sl,x,y,w,h,size=12):
    cd=CategoryChartData(); cd.categories=fy_lab; cd.add_series('Apotex sales',list(fy['Apotex']))
    ch=sl.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED,x,y,w,h,cd).chart
    style_chart(ch,False,size-1); clean_axes(ch,'$#,##0.0,,"M"',True); ch.plots[0].gap_width=60
    ch.category_axis.tick_labels.font.size=Pt(size-1)
    s_=ch.series[0]; s_.format.fill.solid(); s_.format.fill.fore_color.rgb=TEAL
    labels(s_,'$#,##0',size-1,NAVY,XL_LABEL_POSITION.OUTSIDE_END)
    return ch

# real-ish US tile map, coloured by total sales like the Tableau map
def tile_map(sl,ox,oy,T,Gp,label=True):
    lo,hi=st_tot.min(),st_tot.max()
    def shade(v):
        t=(v-lo)/(hi-lo); a=(0xCF,0xE8,0xE5); b=(0x0B,0x5E,0x59)
        return RGBColor(*[int(a[k]+(b[k]-a[k])*t) for k in range(3)])
    inv={v:k for k,v in AB.items()}
    for abv,(cx_,cy_) in TILES.items():
        x_=ox+cx_*(T+Gp); y_=oy+cy_*(T+Gp)
        t=sl.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,Inches(x_),Inches(y_),Inches(T),Inches(T)); t.adjustments[0]=0.12; nostyle(t)
        tf=t.text_frame; tf.margin_left=tf.margin_right=tf.margin_top=tf.margin_bottom=0
        if abv in inv:
            v=st_tot[inv[abv]]; t.fill.solid(); t.fill.fore_color.rgb=shade(v); t.line.fill.background()
            fc=WHITE if (v-lo)/(hi-lo)>0.35 else NAVY
            p_=tf.paragraphs[0]; p_.alignment=PP_ALIGN.CENTER; r_=p_.add_run(); r_.text=abv; r_.font.size=Pt(9 if label else 6); r_.font.bold=True; r_.font.name=FONT; r_.font.color.rgb=fc
            if label:
                p_=tf.add_paragraph(); p_.alignment=PP_ALIGN.CENTER; r_=p_.add_run(); r_.text=f'{v/1e3:.0f}K'; r_.font.size=Pt(6.5); r_.font.name=FONT; r_.font.color.rgb=fc
        else:
            t.fill.solid(); t.fill.fore_color.rgb=RGBColor(0xEA,0xEC,0xE9); t.line.fill.background()
            if label:
                p_=tf.paragraphs[0]; p_.alignment=PP_ALIGN.CENTER; r_=p_.add_run(); r_.text=abv; r_.font.size=Pt(8); r_.font.name=FONT; r_.font.color.rgb=RGBColor(0xB5,0xBC,0xC2)

# ======================= 1 title =======================
sl=prs.slides.add_slide(BL); page[0]+=1
bg=sl.background.fill; bg.solid(); bg.fore_color.rgb=LIGHT
sl.shapes.add_picture(os.path.join(ART,'hero_title.png'),Inches(7.35),0,Inches(W-7.35),prs.slide_height)
accent(sl)
tb(sl,0.7,0.75,6.3,0.3,'BUS4066  •  GROUP 3  •  TABLEAU PROJECT',12,True,TEAL)
tb(sl,0.7,1.2,6.3,1.6,'What drives Apotex sales?',40,True,NAVY)
tb(sl,0.7,2.85,6.2,0.6,'A Tableau analysis of prescription sales, profit, distribution and returns, March 2012 to February 2016',15,False,GREY)
for i,(big,small,c) in enumerate([(M(tot),'Total sales, all suppliers',NAVY),(f"{share['Apotex']*100:.1f}%",'Apotex share of sales',TEAL),(f"+{growth.loc[2015,'Apotex']:.1f}%",'Apotex growth, FY2016',TEAL)]):
    card(sl,0.7+i*2.1,3.9,1.95,1.35)
    tb(sl,0.85+i*2.1,4.05,1.7,0.6,big,24,True,c); tb(sl,0.85+i*2.1,4.65,1.7,0.5,small,11,False,GREY)
r0=sl.shapes.add_shape(MSO_SHAPE.RECTANGLE,Inches(0.7),Inches(5.85),Inches(0.6),Emu(28575)); r0.fill.solid(); r0.fill.fore_color.rgb=TEAL; r0.line.fill.background(); nostyle(r0)
tb(sl,0.7,6.0,6.4,0.4,'Tewodros Gebru   •   Eli Jorayev   •   Baindu Kemokai',14,False,NAVY)
sl.notes_slide.notes_text_frame.text=("Hi, we are Group 3. We built a Tableau workbook on the Apotex sales data to answer one question: what drives Apotex sales, "
"and where should Apotex focus next? Across all suppliers the market is $14.9M; Apotex holds 57.5% of it, and its sales grew 11.7% in the last fiscal year.")

# ======================= 2 executive summary =======================
sl=base2('Executive summary','Apotex leads, but the South and Human-Rx hold it back',icon='search',
 notes="Here are our six findings in one view. Each card matches a sheet or story point in the workbook, and we will walk through them in the same order as our Tableau story.")
rows=[('Market share',f"Apotex holds {share['Apotex']*100:.1f}% of sales and leads 4 of the 5 largest drugs. Competitor B leads Glucophage."),
('Geography',f"The South is the largest region ({M(reg['South'])}) yet Apotex's share there is its lowest ({regap['South']:.1f}%)."),
('Growth',f"Apotex sales fell {abs(growth.loc[2013,'Apotex']):.1f}% in FY2014, then grew {growth.loc[2015,'Apotex']:.1f}% in FY2016, faster than both rivals."),
('Profit',f"Human-Rx is {seg.loc['Human - Rx','Rx Dollars']/tot*100:.0f}% of sales but earns a {seg_m['Human - Rx']:.1f}% margin. Spray and Injectable lose money."),
('Distribution and returns',f"Bigger orders cost more to ship (R² = {r*r:.2f}). {retall/tot*100:.1f}% of sales are returned, mostly for 'no cash'."),
('Recommendation',"Grow Apotex share in the South, piloting Glucophage first, and fix Spray pricing before adding Spray stock.")]
icons=['capsule','pin','trend','layers','truck','bulb']
for i,((k,v),ic) in enumerate(zip(rows,icons)):
    cx=0.6+(i%3)*4.1; cy=1.75+(i//3)*2.5
    last=(k=='Recommendation')
    card(sl,cx,cy,3.9,2.3,NAVY if last else WHITE)
    icon_badge(sl,cx+0.25,cy+0.25,0.6,ic,ORANGE if last else TEAL)
    tb(sl,cx+1.0,cy+0.38,2.7,0.4,k,15,True,WHITE if last else TEAL)
    tb(sl,cx+0.25,cy+1.0,3.45,1.25,v,12.5,False,WHITE if last else NAVY)

# ======================= 3 how we built it =======================
sl=base2('How we built the workbook','One Excel source, related on Order ID',icon='clip',
 notes=("We connected Tableau straight to the Excel file. Rx is the main table, and DrugDistribution, Returns and Sales Managers are related to it on Order ID. "
 "We used relationships, not joins, so sales are not double-counted when an order has several shipments. We set the fiscal year to start in March, because the data runs "
 "from March 2012 to February 2016. Tableau names each fiscal year by the year it ends, so FY2013 means March 2012 to February 2013. "
 "On the right are the calculated fields we wrote."))
# data model diagram
def box(x,y,w,h,text,fill,fc):
    c=card(sl,x,y,w,h,fill); tb(sl,x,y,w,h,text,14,True,fc,PP_ALIGN.CENTER,MSO_ANCHOR.MIDDLE)
box(0.8,3.35,1.8,0.7,'Rx',TEAL,WHITE)
for i,(nm) in enumerate(['DrugDistribution','Returns','Sales Managers']):
    yy=2.15+i*1.2
    ln=sl.shapes.add_connector(1,Inches(2.6),Inches(3.7),Inches(3.5),Inches(yy+0.35)); ln.line.color.rgb=GREY; ln.line.width=Pt(1.5)
    box(3.5,yy,2.4,0.7,nm,WHITE,NAVY)
tb(sl,0.8,5.75,5.4,1.0,[[('Related on ',False,GREY),('Order ID',True,NAVY),(' (relationships, not joins).',False,GREY)],
   [('Fiscal year starts in ',False,GREY),('March',True,NAVY),('. FY2013 = Mar 2012 to Feb 2013.',False,GREY)],
   [('Dispensed State has the ',False,GREY),('State/Province',True,NAVY),(' role, country fixed to United States.',False,GREY)]],12)
card(sl,6.5,1.95,6.25,4.6,WHITE)
tb(sl,6.8,2.15,5.8,0.3,'Calculated fields',13,True,TEAL)
calcs=[('Profit Margin','SUM([Rx Profit]) / SUM([Rx Dollars])'),
('Makes a loss','SUM([Rx Profit]) < 0'),
('Share of Drug Sales','SUM([Rx Dollars]) / MIN({FIXED [Drug Name] : SUM([Rx Dollars])})'),
('Share of Region Sales','SUM([Rx Dollars]) / MIN({FIXED [Dispensed Region] : SUM([Rx Dollars])})'),
('YoY Growth','(SUM([Rx Dollars]) - LOOKUP(SUM([Rx Dollars]),-1)) / LOOKUP(SUM([Rx Dollars]),-1)')]
yy=2.6
for nm,f in calcs:
    tb(sl,6.8,yy,5.8,0.3,nm,12.5,True,NAVY)
    s_=tb(sl,6.8,yy+0.3,5.8,0.45,f,10.5,False,GREY)
    for p in s_.text_frame.paragraphs:
        for rn in p.runs: rn.font.name='Courier New'
    yy+=0.76

# ======================= 4 dashboard =======================
sl=base2('Story point 1  •  Dashboard','Apotex holds 57.5% of $14.9M in sales',
 'The "Apotex sales overview" dashboard. Clicking a state on the map filters the other three charts.',icon='chart',sheet='Apotex sales overview (dashboard)',
 notes=("This is our dashboard. Top left is total sales by state for all suppliers. Top right is Apotex sales by fiscal year. "
 "Bottom left is each supplier's share of every region, and bottom right is the share of the five largest drugs. "
 "The map works as a filter: if I click Texas, the other three charts show Texas only. The headline is that Apotex holds 57.5% of the $14.9M market."))
frame=card(sl,0.5,2.0,12.35,4.75,WHITE)
tb(sl,0.7,2.08,6,0.3,'Sales by state, all suppliers',11.5,True,NAVY)
tile_map(sl,1.55,2.38,0.215,0.03,label=False)
tb(sl,6.85,2.08,6,0.3,'Apotex sales by fiscal year',11.5,True,NAVY)
fy_chart(sl,Inches(6.8),Inches(2.35),Inches(5.95),Inches(1.95),10)
tb(sl,0.7,4.42,6,0.3,'Apotex share by region',11.5,True,NAVY)
region_chart(sl,Inches(0.6),Inches(4.65),Inches(6.0),Inches(2.05),9,False)
tb(sl,6.85,4.42,6,0.3,'Apotex leads 4 of the 5 largest drugs',11.5,True,NAVY)
top5_chart(sl,Inches(6.8),Inches(4.65),Inches(5.95),Inches(2.05),9,False)
# legend chips
for i,(nm,c) in enumerate(SUP_COL.items()):
    xx=9.2+i*1.25
    d=sl.shapes.add_shape(MSO_SHAPE.RECTANGLE,Inches(xx),Inches(1.66),Inches(0.16),Inches(0.16)); d.fill.solid(); d.fill.fore_color.rgb=c; d.line.fill.background(); nostyle(d)
    tb(sl,xx+0.22,1.62,1.0,0.25,nm,10,False,GREY)

# ======================= 5 competition (dashboard part) =======================
sl=base2('Inside the dashboard  •  Competition','Apotex leads 4 of the 5 largest drugs',
 'Each bar shows a supplier\'s share of that drug\'s sales (Share of Drug Sales). Glucophage is the exception, led by Competitor B.',icon='capsule',sheet='Apotex leads 4 of the 5 largest drugs',
 notes=("This sheet zooms into the bottom-right chart. We used a Top 5 filter on Drug Name by total sales, and the Share of Drug Sales calculation, "
 "which divides each supplier's sales by that drug's total. Apotex leads Alli, Orapred, Oxacillin Sodium and Zofran. Glucophage is the one big drug where Competitor B leads, "
 f"with {top.loc['Glucophage','Competitor B']/top.loc['Glucophage','tot']*100:.1f}% against Apotex's {top.loc['Glucophage','Apotex']/top.loc['Glucophage','tot']*100:.1f}%. Keep Glucophage in mind; we come back to it at the end."))
card(sl,0.45,2.0,12.4,4.3,WHITE)
top5_chart(sl,Inches(0.55),Inches(2.1),Inches(8.6),Inches(4.1),12)
tb(sl,9.4,2.3,3.3,0.3,'Total sales of each drug',12,True,TEAL); yy=2.75
for d_ in top.index:
    tb(sl,9.4,yy,2.2,0.35,d_,12.5,d_=='Glucophage',RED if d_=='Glucophage' else NAVY); tb(sl,11.5,yy,1.2,0.35,K(top.loc[d_,'tot']),12.5,False,NAVY,PP_ALIGN.RIGHT); yy+=0.42
tb(sl,9.4,5.0,3.3,1.2,f"Across all {rx['Drug Name'].nunique():,} drugs, Apotex's share is {share['Apotex']*100:.1f}%.",12.5,False,NAVY)

# ======================= 6 geography (dashboard part) =======================
sl=base2('Inside the dashboard  •  Geography','The South is the biggest region, but Apotex\'s weakest',
 'Left: total sales by state, all suppliers (darker = more sales). Right: each supplier\'s share of every region.',icon='pin',sheet='Sales by state, all suppliers  +  Apotex share by region',
 notes=("On the left is the map sheet. Massachusetts ($836K) and New York ($832K) are the biggest states. On the right is the region sheet, with Share of Region Sales as labels. "
 f"The South is the largest region at {M(reg['South'])}, but Apotex has its lowest share there, {regap['South']:.1f}%. "
 f"If Apotex matched its company-wide share of 57.5% in the South, it would gain about {K(uplift)} in sales."))
card(sl,0.45,2.0,6.3,4.3,WHITE)
tile_map(sl,0.5,2.2,0.44,0.04,True)
card(sl,6.95,2.0,5.9,3.05,WHITE)
region_chart(sl,Inches(7.0),Inches(2.05),Inches(5.8),Inches(2.95),10,True)
c_=card(sl,6.95,5.2,5.9,1.1,NAVY)
tb(sl,7.15,5.3,5.5,0.95,f"Matching Apotex's 57.5% company-wide share in the South is worth about {K(uplift)} in extra sales.",13,False,WHITE,anchor=MSO_ANCHOR.MIDDLE)

# ======================= 7 FY sales =======================
sl=base2('Story point 2  •  Apotex performance','Apotex sales fell 21% in FY2014, then recovered',
 'Apotex sales by fiscal year (March to February). Tableau names each fiscal year by the year it ends.',icon='trend',sheet='Apotex sales by fiscal year',
 notes=("This sheet is filtered to Apotex only, with Order Date as fiscal year on columns. Sales fell from $2.47M in FY2013 to $1.95M in FY2014, a 21.3% drop. "
 "They were flat in FY2015 and then climbed to $2.19M in FY2016. Apotex has not yet got back to its FY2013 level."))
card(sl,0.45,2.0,7.6,4.3,WHITE)
fy_chart(sl,Inches(0.55),Inches(2.1),Inches(7.4),Inches(4.1),13)
callout(sl,8.5,2.2,4.3,f"{growth.loc[2013,'Apotex']:.1f}%",'Drop from FY2013 to FY2014, Apotex\'s biggest yearly change.',RED,1.3)
callout(sl,8.5,3.75,4.3,M(fy.loc[2012,'Apotex']-fy.loc[2015,'Apotex']),'Gap still to close to get back to the FY2013 level.',NAVY,1.3)

# ======================= 8 YoY =======================
sl=base2('Story point 3  •  Apotex performance','Apotex grew 11.7% in FY2016, fastest of the three',
 'Year-over-year growth in sales by supplier (YoY Growth calculation). FY2013 has no prior year, so it is blank.',icon='trend',sheet='Year-over-year growth',
 notes=("YoY Growth is a table calculation using LOOKUP to compare each year with the one before, calculated separately for each supplier. "
 "Apotex had the deepest fall in FY2014, but in FY2016 it grew 11.7%, ahead of Competitor B at 8.4% and Competitor A at 3.0%. So Apotex has momentum."))
cd=CategoryChartData(); cd.categories=fy_lab[1:]
for s_ in ['Apotex','Competitor A','Competitor B']: cd.add_series(s_,[growth.loc[y,s_]/100 for y in fy.index[1:]])
card(sl,0.45,2.0,8.2,4.3,WHITE)
ch=sl.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS,Inches(0.55),Inches(2.1),Inches(8.0),Inches(4.1),cd).chart
style_chart(ch,True,11); clean_axes(ch,'0%',True)
ch.category_axis.tick_label_position=XL_TICK_LABEL_POSITION.LOW
for s_ in ch.series:
    s_.format.line.color.rgb=SUP_COL[s_.name]; s_.format.line.width=Pt(3 if s_.name=='Apotex' else 2); s_.smooth=False
    s_.marker.style=8; s_.marker.size=8; s_.marker.format.fill.solid(); s_.marker.format.fill.fore_color.rgb=SUP_COL[s_.name]; s_.marker.format.line.fill.background()
    labels(s_,'+0.0%;-0.0%',10,SUP_COL[s_.name] if s_.name!='Competitor B' else GREY,XL_LABEL_POSITION.RIGHT)
    POS={'Apotex':['BELOW','ABOVE','ABOVE'],'Competitor A':['ABOVE','BELOW','BELOW'],'Competitor B':['ABOVE','ABOVE','RIGHT']}
    for k,ps in enumerate(POS[s_.name]):
        dl=s_.points[k].data_label; dl.position=getattr(XL_LABEL_POSITION,ps); dl.font.size=Pt(10); dl.font.bold=(s_.name=='Apotex'); dl.font.color.rgb=SUP_COL[s_.name] if s_.name!='Competitor B' else GREY
tb(sl,9.0,2.15,3.9,0.3,'FY2016 growth',12,True,TEAL); yy=2.6
for s_ in ['Apotex','Competitor B','Competitor A']:
    v=growth.loc[2015,s_]; tb(sl,9.0,yy,2.5,0.4,s_,15,s_=='Apotex',NAVY); tb(sl,11.4,yy,1.3,0.4,f'{v:+.1f}%',15,True,TEAL if s_=='Apotex' else NAVY,PP_ALIGN.RIGHT); yy+=0.5
tb(sl,9.0,4.3,3.9,1.8,f"Apotex's share of sales fell to {fyshare.loc[2013,'Apotex']:.1f}% in FY2014 and rebuilt to {fyshare.loc[2015,'Apotex']:.1f}% by FY2016.",13,False,NAVY)

# ======================= 9 segment =======================
sl=base2('Story point 4  •  Product economics','Human-Rx brings 34% of sales but earns only a 3.0% margin',
 'Sales by market segment, all suppliers. Labels show Profit Margin; darker bars earn more profit.',icon='layers',sheet='Segment sales and margin',
 notes=("Here Market Segment is on rows, sales on columns, profit on colour and the Profit Margin calculation as the label. "
 f"Animal is the biggest segment at {M(seg.loc['Animal','Rx Dollars'])} with a 14.3% margin. Human-Rx is second at {M(seg.loc['Human - Rx','Rx Dollars'])}, "
 "34% of sales, but its margin is only 3.0%. So more Human-Rx volume does not mean much more profit."))
order=['Animal','Human - Rx','Human - OTC']
cd=CategoryChartData(); cd.categories=list(reversed(order)); cd.add_series('Sales',[seg.loc[s,'Rx Dollars'] for s in reversed(order)])
card(sl,0.45,2.0,7.8,4.3,WHITE)
ch=sl.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED,Inches(0.55),Inches(2.1),Inches(7.6),Inches(4.1),cd).chart
style_chart(ch,False,12); clean_axes(ch,'$#,##0.0,,"M"',True); ch.plots[0].gap_width=50
s_=ch.series[0]; s_.format.fill.solid(); s_.format.fill.fore_color.rgb=TEAL
cols={'Animal':RGBColor(0x0B,0x5E,0x59),'Human - OTC':RGBColor(0x3E,0x9A,0x93),'Human - Rx':RGBColor(0xA9,0xD3,0xCF)}
for i,sg in enumerate(reversed(order)):
    p=s_.points[i]; p.format.fill.solid(); p.format.fill.fore_color.rgb=cols[sg]
    tf=p.data_label.text_frame; tf.text=f"{M(seg.loc[sg,'Rx Dollars'])}  •  {seg_m[sg]:.1f}% margin"
    rn=tf.paragraphs[0].runs[0]; rn.font.size=Pt(12); rn.font.bold=True; rn.font.color.rgb=RED if sg=='Human - Rx' else NAVY
    p.data_label.position=XL_LABEL_POSITION.OUTSIDE_END
ch.value_axis.maximum_scale=9e6
tb(sl,8.7,2.15,4.1,0.3,'Profit by segment',12,True,TEAL); yy=2.6
for sg in order:
    tb(sl,8.7,yy,2.4,0.4,sg,15,False,NAVY); tb(sl,11.0,yy,1.7,0.4,K(seg.loc[sg,'Rx Profit']),15,True,RED if sg=='Human - Rx' else NAVY,PP_ALIGN.RIGHT); yy+=0.5
tb(sl,8.7,4.4,4.1,1.6,f"Apotex follows the same pattern: its Human-Rx margin is {ap[ap['Market Segment']=='Human - Rx']['Rx Profit'].sum()/ap[ap['Market Segment']=='Human - Rx']['Rx Dollars'].sum()*100:.1f}%, against {ap[ap['Market Segment']=='Animal']['Rx Profit'].sum()/ap[ap['Market Segment']=='Animal']['Rx Dollars'].sum()*100:.1f}% in Animal.",13,False,NAVY)

# ======================= 10 dosage form =======================
sl=base2('Story point 5  •  Product economics','Sprays and injectables lose money',
 'Profit for the 10 largest dosage forms by sales. Orange bars are forms where the Makes a loss calculation is true.',icon='layers',sheet='Profit by dosage form',
 notes=("We filtered Drug Dosage Form to the top 10 by sales and coloured the bars with the Makes a loss calculation. "
 f"Two forms lose money: Spray loses {K(-form.loc['Spray','Rx Profit'])} and Injectable loses {K(-form.loc['Injectable','Rx Profit'])}. "
 "Spray is a big seller, so adding Spray stock would make the loss bigger unless pricing or costs change."))
f10=form.head(10).sort_index()
cd=CategoryChartData(); cd.categories=list(reversed(list(f10.index))); cd.add_series('Profit',list(reversed(list(f10['Rx Profit']))))
card(sl,0.45,2.0,9.0,4.3,WHITE)
ch=sl.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED,Inches(0.55),Inches(2.1),Inches(8.8),Inches(4.1),cd).chart
style_chart(ch,False,11); clean_axes(ch,'$#,##0,"K";-$#,##0,"K"',True); ch.plots[0].gap_width=40
ch.category_axis.tick_label_position=XL_TICK_LABEL_POSITION.LOW
s_=ch.series[0]; s_.invert_if_negative=False; s_.format.fill.solid(); s_.format.fill.fore_color.rgb=RGBColor(0x4F,0x7C,0xA3)
for i,v in enumerate(reversed(list(f10['Rx Profit']))):
    if v<0: p=s_.points[i]; p.format.fill.solid(); p.format.fill.fore_color.rgb=ORANGE
labels(s_,'$#,##0;-$#,##0',10,NAVY,XL_LABEL_POSITION.OUTSIDE_END)
callout(sl,9.8,2.2,3.0,f"-{K(-form.loc['Spray','Rx Profit'])}",f"Spray loss on {M(form.loc['Spray','Rx Dollars'])} of sales.",ORANGE,1.3)
callout(sl,9.8,3.8,3.0,f"-{K(-form.loc['Injectable','Rx Profit'])}","Injectable loss.",ORANGE,1.0)
tb(sl,9.8,5.2,3.0,1.0,f"Apotex accounts for {K(-ap[ap['Drug Dosage Form']=='Spray']['Rx Profit'].sum())} of the Spray loss.",12.5,False,NAVY)

# ======================= 11 distribution scatter =======================
sl=base2('Story point 6  •  Distribution','Bigger orders cost more to ship (R² = 0.26)',
 f"Each dot is one of the {len(o):,} orders: sales against distribution cost, with a linear trend line.",icon='truck',sheet='Sales vs distribution cost',
 notes=("Each mark is one order, because Order ID is on Detail. The trend line slopes up, so bigger orders do cost more to ship. "
 f"But R-squared is only 0.26, which means order size explains about a quarter of the variation in distribution cost (correlation r = {r:.2f}). "
 f"Distribution costs are also small, only {dd['Distribution Costs'].sum()/tot*100:.1f}% of sales, so they are not a major profit driver."))
xy=XyChartData(); se=xy.add_series('Orders')
for a,b in zip(o.s,o.cost): se.add_data_point(a,b)
card(sl,0.45,2.0,7.8,4.3,WHITE)
ch=sl.shapes.add_chart(XL_CHART_TYPE.XY_SCATTER,Inches(0.55),Inches(2.1),Inches(7.6),Inches(4.1),xy).chart
style_chart(ch,False,10)
va=ch.value_axis; va.has_major_gridlines=True; va.major_gridlines.format.line.color.rgb=RGBColor(0xE4,0xE6,0xE4); va.tick_labels.number_format='$#,##0'; va.tick_labels.number_format_is_linked=False; va.format.line.fill.background()
va.has_title=True; va.axis_title.text_frame.text='Distribution costs'; va.axis_title.text_frame.paragraphs[0].runs[0].font.size=Pt(10)
ca=ch.category_axis; ca.minimum_scale=0; ca.maximum_scale=100000; ca.tick_labels.number_format='$#,##0,"K"'; ca.tick_labels.number_format_is_linked=False; ca.has_major_gridlines=False
ca.has_title=True; ca.axis_title.text_frame.text='Rx Dollars per order'; ca.axis_title.text_frame.paragraphs[0].runs[0].font.size=Pt(10)
s_=ch.series[0]; s_.format.line.fill.background(); s_.marker.style=8; s_.marker.size=4; s_.marker.format.fill.solid(); s_.marker.format.fill.fore_color.rgb=RGBColor(0x4F,0x7C,0xA3); s_.marker.format.line.fill.background()
ser=s_._element
tl=etree.SubElement(ser,qn('c:trendline'))
sp=etree.SubElement(tl,qn('c:spPr')); ln=etree.SubElement(sp,qn('a:ln'),w='28575'); sf=etree.SubElement(ln,qn('a:solidFill')); etree.SubElement(sf,qn('a:srgbClr'),val='1B364A')
etree.SubElement(tl,qn('c:trendlineType'),val='linear'); etree.SubElement(tl,qn('c:dispRSqr'),val='0'); etree.SubElement(tl,qn('c:dispEq'),val='0')
xv=ser.find(qn('c:xVal')); xv.addprevious(tl)
callout(sl,8.6,2.2,4.2,f'R² = {r*r:.2f}',f'Order size explains about a quarter of the variation in shipping cost (r = {r:.2f}).',TEAL,1.4)
tb(sl,8.6,3.85,4.2,0.3,'Average cost per order by method',12,True,TEAL); yy=4.25
for mt in meth.sort_values('cost',ascending=False).index:
    tb(sl,8.6,yy,2.7,0.35,mt,13,False,NAVY); tb(sl,11.2,yy,1.4,0.35,f"${meth.loc[mt,'cost']:.2f}",13,True,NAVY,PP_ALIGN.RIGHT); yy+=0.4
tb(sl,8.6,5.55,4.2,0.7,f"Distribution costs are only {dd['Distribution Costs'].sum()/tot*100:.1f}% of sales.",12.5,False,GREY)

# ======================= 12 returns =======================
sl=base2('Story point 7  •  Returns','$1.65M was returned; "no cash" is the top reason',
 f"Sales on returned orders by reason (Null, meaning not returned, is excluded). {retall/tot*100:.1f}% of all sales were returned.",icon='return',sheet='Returns by reason',
 notes=("This sheet uses the Returns table through the Order ID relationship. We excluded Null, which is orders that were not returned. "
 f"{M(retall)} of sales, {retall/tot*100:.1f}%, came back. The biggest reason is the pharmacy having no cash to pay, at $514,722. "
 "Apotex has the lowest return rate of the three suppliers, which is a strength to protect."))
rs=retreason.sort_values()
cd=CategoryChartData(); cd.categories=[c.replace('Returned due to ','') for c in rs.index]; cd.add_series('Returned sales',list(rs.values))
card(sl,0.45,2.0,7.6,4.3,WHITE)
ch=sl.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED,Inches(0.55),Inches(2.1),Inches(7.4),Inches(4.1),cd).chart
style_chart(ch,False,12); clean_axes(ch,None,hide_val=True); ch.plots[0].gap_width=50
s_=ch.series[0]; s_.format.fill.solid(); s_.format.fill.fore_color.rgb=RGBColor(0x4F,0x7C,0xA3)
p=s_.points[len(rs)-1]; p.format.fill.solid(); p.format.fill.fore_color.rgb=NAVY
labels(s_,'$#,##0',12,NAVY,XL_LABEL_POSITION.OUTSIDE_END)
tb(sl,8.4,2.15,4.4,0.3,'Share of sales returned',12,True,TEAL); yy=2.6
for s__ in ['Apotex','Competitor A','Competitor B']:
    tb(sl,8.4,yy,2.6,0.4,s__,15,s__=='Apotex',NAVY); tb(sl,11.0,yy,1.3,0.4,f'{retrate[s__]:.1f}%',15,True,TEAL if s__=='Apotex' else NAVY,PP_ALIGN.RIGHT); yy+=0.5
tb(sl,8.4,4.3,4.4,1.6,"Apotex has the lowest return rate. Clear payment terms and credit checks would protect any new stock placed with pharmacies.",13,False,NAVY)

# ======================= 13 glucophage =======================
sl=base2('Story point 8  •  Opportunity','Glucophage sells best in the South ($111,653)',
 'Glucophage sales by region, all suppliers. This is the drug where Competitor B leads.',icon='target',sheet='Glucophage by region',
 notes=(f"We filtered to Glucophage, the one big drug Apotex does not lead. The South is by far its biggest region at $111,653, about {greg['South']/greg.sum()*100:.0f}% of all Glucophage sales. "
 f"In the South, Competitor B has {gsup.get('Competitor B',0):.0f}% and Apotex {gsup.get('Apotex',0):.0f}%. "
 "So the South and Glucophage point to the same place: that is where Apotex has the most room to grow."))
cd=CategoryChartData(); cd.categories=list(reversed(list(greg.index))); cd.add_series('Glucophage sales',list(reversed(list(greg.values))))
card(sl,0.45,2.0,7.6,4.3,WHITE)
ch=sl.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED,Inches(0.55),Inches(2.1),Inches(7.4),Inches(4.1),cd).chart
style_chart(ch,False,13); clean_axes(ch,None,hide_val=True); ch.plots[0].gap_width=45
s_=ch.series[0]; s_.format.fill.solid(); s_.format.fill.fore_color.rgb=RGBColor(0x9A,0xC4,0xC0)
p=s_.points[len(greg)-1]; p.format.fill.solid(); p.format.fill.fore_color.rgb=TEAL
labels(s_,'$#,##0',13,NAVY,XL_LABEL_POSITION.OUTSIDE_END)
callout(sl,8.4,2.2,4.4,f"{greg['South']/greg.sum()*100:.0f}%",'of all Glucophage sales are in the South.',TEAL,1.2)
tb(sl,8.4,3.65,4.4,0.3,'Who sells Glucophage in the South',12,True,TEAL); yy=4.05
for s__ in ['Competitor B','Apotex','Competitor A']:
    tb(sl,8.4,yy,2.6,0.4,s__,14,s__=='Apotex',NAVY); tb(sl,11.0,yy,1.3,0.4,f"{gsup.get(s__,0):.1f}%",14,True,RED if s__=='Competitor B' else NAVY,PP_ALIGN.RIGHT); yy+=0.45
tb(sl,8.4,5.5,4.4,0.7,f"Only {gs['Order ID'].nunique()} South orders, so a pilot should come before a full roll-out.",12,False,GREY)

# ======================= 14 recommendation =======================
sl=base2('Recommendation','Grow share in the South, starting with Glucophage',icon='bulb',
 notes=("Putting the story together, we have four recommendations. First, focus on the South: it is the biggest region and Apotex's weakest. "
 "Second, pilot Glucophage there, because it is the drug where a competitor leads and most of its sales are in the South. "
 "Third, do not add Spray stock until pricing is fixed, because Spray loses money. Fourth, measure the pilot with the same dashboard, filtered to the South."))
acts=[('1','Prioritise the South',f"Largest region ({M(s_tot)}) and Apotex's lowest share ({s_ap/s_tot*100:.1f}%). Matching the company average adds about {K(uplift)}."),
('2','Pilot Glucophage there',f"The South is {gs['Rx Dollars'].sum()/g['Rx Dollars'].sum()*100:.0f}% of Glucophage sales and Competitor B leads ({gsup.get('Competitor B',0):.0f}% vs Apotex {gsup.get('Apotex',0):.0f}%)."),
('3','Hold Spray inventory',f"Review Spray pricing and cost first; more Spray stock would add to a {K(-form.loc['Spray','Rx Profit'])} loss."),
('4','Track it on the dashboard',"Filter the dashboard to the South and watch Apotex share, sales growth and returns each quarter.")]
sl.shapes.add_picture(os.path.join(ART,'hero_strip.png'),Inches(0.14),Inches(5.62),Inches(W-0.14),Inches((W-0.14)*240/2640))
icons=['target','capsule','hold','chart']
for i,((n,h_,t),ic) in enumerate(zip(acts,icons)):
    cx=0.6+(i%2)*6.15; cy=1.6+(i//2)*1.95
    card(sl,cx,cy,5.95,1.78)
    icon_badge(sl,cx+0.25,cy+0.28,0.7,ic,TEAL if i<2 else (ORANGE if i==2 else NAVY))
    tb(sl,cx+1.15,cy+0.25,4.6,0.4,f'{n}.  {h_}',16,True,NAVY)
    tb(sl,cx+1.15,cy+0.68,4.6,1.05,t,12,False,NAVY)

# ======================= 15 appendix =======================
sl=base2('Appendix','Workbook contents and data notes',icon='clip',
 notes="This slide is for reference: the full list of what is in the workbook and how we handled the data.")
card(sl,0.6,1.7,5.9,4.95,WHITE)
tb(sl,0.85,1.88,5.5,0.3,'In the workbook',13,True,TEAL)
items=['Apotex leads 4 of the 5 largest drugs','Sales by state, all suppliers','Apotex share by region','Segment sales and margin','Profit by dosage form',
'Apotex sales by fiscal year','Year-over-year growth','Sales vs distribution cost','Returns by reason','Glucophage by region']
bx=tb(sl,0.85,2.3,5.5,3.2,[[(f'{i+1}.  ',True,TEAL),(t,False,NAVY)] for i,t in enumerate(items)],12); para_spacing(bx,3)
tb(sl,0.85,5.6,5.5,0.9,[[('Dashboard: ',True,NAVY),('Apotex sales overview (1366 x 768)',False,NAVY)],[('Story: ',True,NAVY),('What drives Apotex sales (8 points)',False,NAVY)]],12)
card(sl,6.8,1.7,5.9,4.95,WHITE)
tb(sl,7.05,1.88,5.5,0.3,'Data notes',13,True,TEAL)
notes_=[f"Source: Apotex Sales Data Excel file. Rx has {len(rx):,} order lines; {len(o):,} orders in total.",
"Sales = Rx Dollars. Shares divide by a FIXED total for the drug or region.",
"Order dates come from DrugDistribution, linked to Rx by Order ID.",
"Fiscal year starts in March; Tableau names it by its end year.",
"Returned sales = Rx Dollars on orders listed in the Returns table.",
"R² and the trend line are Tableau's linear model across all orders."]
bx=tb(sl,7.05,2.3,5.5,4.2,[[('•  '+n_,False,NAVY)] for n_ in notes_],12); para_spacing(bx,8)

# ======================= 16 end =======================
sl=prs.slides.add_slide(BL); page[0]+=1
bg=sl.background.fill; bg.solid(); bg.fore_color.rgb=LIGHT
sl.shapes.add_picture(os.path.join(ART,'hero_end.png'),Inches(7.35),0,Inches(W-7.35),prs.slide_height)
accent(sl)
tb(sl,0.7,2.2,6.3,0.4,'THANK YOU',13,True,TEAL)
tb(sl,0.7,2.65,6.3,1.0,'Questions?',44,True,NAVY)
tb(sl,0.7,3.75,6.2,0.9,'Grow Apotex share in the South, pilot Glucophage first, and fix Spray pricing before adding stock.',16,False,GREY)
tb(sl,0.7,6.0,6.4,0.4,'Tewodros Gebru   •   Eli Jorayev   •   Baindu Kemokai',14,False,NAVY)
sl.notes_slide.notes_text_frame.text="Thank you. We are happy to take questions, and we can open the Tableau workbook live to answer any of them."
prs.save(OUT)
print('ok',page[0])
