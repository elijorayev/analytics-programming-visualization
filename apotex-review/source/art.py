import math, random, sys, os
from PIL import Image, ImageDraw, ImageFilter
OUT=sys.argv[1]
NAVY=(27,54,74); TEAL=(11,127,120); ORANGE=(224,159,62); WHITE=(255,255,255); MINT=(185,217,214); GREY=(154,168,179); RED=(192,57,43)
S=4

def canvas(w,h,bg=(0,0,0,0)): return Image.new('RGBA',(w*S,h*S),bg)
def save(im,name,w,h): im.resize((w,h),Image.LANCZOS).save(os.path.join(OUT,name))

def capsule(d,cx,cy,L,Wd,ang,c1,c2,outline=None,ow=0):
    # draw capsule as two halves via polygon approximation
    a=math.radians(ang); ux,uy=math.cos(a),math.sin(a); px,py=-uy,ux
    r=Wd/2; half=L/2-r
    def half_poly(sign,color):
        pts=[]
        # straight part from center to end, then semicircle
        e=(cx+ux*half*sign, cy+uy*half*sign)
        pts.append((cx+px*r,cy+py*r)); pts.append((e[0]+px*r,e[1]+py*r))
        for k in range(0,181,6):
            t=math.radians(k)
            vx=px*math.cos(t)+ux*sign*math.sin(t); vy=py*math.cos(t)+uy*sign*math.sin(t)
            pts.append((e[0]+vx*r,e[1]+vy*r))
        pts.append((cx-px*r,cy-py*r))
        d.polygon(pts,fill=color)
    half_poly(1,c1); half_poly(-1,c2)
    if outline:
        # outline: simple stroke via lines
        pass
def tablet(d,cx,cy,r,color,line=None):
    d.ellipse([cx-r,cy-r,cx+r,cy+r],fill=color)
    if line: d.line([cx-r*0.7,cy,cx+r*0.7,cy],fill=line,width=max(2,int(r*0.12)))

# ---------- icons (stroke style, white on transparent; placed in teal circle in pptx) ----------
def icon(name,fn,col=WHITE):
    N=256; im=canvas(N,N); d=ImageDraw.Draw(im); lw=int(16*S)
    fn(d,N*S,lw,col); save(im,f'icon_{name}.png',N,N)

def rr(d,box,r,col,lw): d.rounded_rectangle(box,radius=r,outline=col,width=lw)

def ic_capsule(d,N,lw,c):
    capsule(d,N*0.5,N*0.5,N*0.78,N*0.3,-40,c,(255,255,255,90))
def ic_pin(d,N,lw,c):
    cx,cy,r=N*0.5,N*0.4,N*0.25
    d.ellipse([cx-r,cy-r,cx+r,cy+r],outline=c,width=lw)
    d.polygon([(cx-r*0.86,cy+r*0.5),(cx+r*0.86,cy+r*0.5),(cx,N*0.9)],fill=c)
    d.ellipse([cx-r,cy-r,cx+r,cy+r],fill=None,outline=c,width=lw)
    d.ellipse([cx-r+lw,cy-r+lw,cx+r-lw,cy+r-lw],fill=(0,0,0,0))
    d.polygon([(cx-r*0.55,cy+r*0.75),(cx+r*0.55,cy+r*0.75),(cx,N*0.8)],fill=(0,0,0,0))
    d.ellipse([cx-r*0.35,cy-r*0.35,cx+r*0.35,cy+r*0.35],fill=c)
def ic_layers(d,N,lw,c):
    for k,y in enumerate([0.62,0.48,0.34]):
        pts=[(N*0.5,N*(y-0.13)),(N*0.85,N*y),(N*0.5,N*(y+0.13)),(N*0.15,N*y)]
        d.polygon(pts,fill=c if k==2 else None,outline=c,width=lw//2 if k<2 else 1)
        if k<2: d.line(pts+[pts[0]],fill=c,width=lw//2,joint='curve')
def ic_bottle(d,N,lw,c):
    rr(d,[N*0.3,N*0.38,N*0.7,N*0.88],N*0.06,c,lw)
    d.rectangle([N*0.4,N*0.2,N*0.6,N*0.38],fill=c)
    d.rectangle([N*0.36,N*0.12,N*0.64,N*0.2],fill=c)
    d.line([N*0.38,N*0.6,N*0.62,N*0.6],fill=c,width=lw//2); d.line([N*0.5,N*0.48,N*0.5,N*0.72],fill=c,width=lw//2)
def ic_trend(d,N,lw,c):
    d.line([N*0.14,N*0.14,N*0.14,N*0.86,N*0.88,N*0.86],fill=c,width=lw//2,joint='curve')
    pts=[(N*0.24,N*0.68),(N*0.42,N*0.5),(N*0.56,N*0.6),(N*0.8,N*0.3)]
    d.line(pts,fill=c,width=lw,joint='curve')
    d.polygon([(N*0.86,N*0.22),(N*0.68,N*0.27),(N*0.82,N*0.41)],fill=c)
def ic_truck(d,N,lw,c):
    rr(d,[N*0.08,N*0.3,N*0.6,N*0.7],N*0.03,c,lw)
    d.line([N*0.6,N*0.42,N*0.78,N*0.42,N*0.92,N*0.56,N*0.92,N*0.7,N*0.6,N*0.7],fill=c,width=lw,joint='curve')
    for x in [0.27,0.75]:
        r=N*0.09; d.ellipse([N*x-r,N*0.72-r,N*x+r,N*0.72+r],fill=c)
def ic_return(d,N,lw,c):
    bb=[N*0.18,N*0.18,N*0.82,N*0.82]
    d.arc(bb,215,505,fill=c,width=lw)
    cx,cy,r=N*0.5,N*0.5,N*0.32-lw/2
    ex,ey=cx+r*math.cos(math.radians(215)),cy+r*math.sin(math.radians(215))
    d.polygon([(ex-N*0.13,ey-N*0.02),(ex+N*0.1,ey-N*0.04),(ex-N*0.03,ey+N*0.16)],fill=c)
def ic_bulb(d,N,lw,c):
    cx,cy,r=N*0.5,N*0.4,N*0.25
    d.arc([cx-r,cy-r,cx+r,cy+r],140,400,fill=c,width=lw)
    d.line([cx-r*0.75,cy+r*0.65,cx-r*0.45,N*0.7],fill=c,width=lw); d.line([cx+r*0.75,cy+r*0.65,cx+r*0.45,N*0.7],fill=c,width=lw)
    d.line([N*0.38,N*0.72,N*0.62,N*0.72],fill=c,width=lw); d.line([N*0.41,N*0.84,N*0.59,N*0.84],fill=c,width=lw)
def ic_clip(d,N,lw,c):
    rr(d,[N*0.22,N*0.16,N*0.78,N*0.9],N*0.05,c,lw)
    d.rectangle([N*0.38,N*0.1,N*0.62,N*0.22],fill=c)
    for y in [0.42,0.58,0.74]: d.line([N*0.34,N*y,N*0.66,N*y],fill=c,width=lw//2)
def ic_search(d,N,lw,c):
    r=N*0.24; cx,cy=N*0.42,N*0.42
    d.ellipse([cx-r,cy-r,cx+r,cy+r],outline=c,width=lw)
    d.line([cx+r*0.7,cy+r*0.7,N*0.86,N*0.86],fill=c,width=int(lw*1.4))
def ic_target(d,N,lw,c):
    for r in [0.36,0.22]: d.ellipse([N*(0.5-r),N*(0.5-r),N*(0.5+r),N*(0.5+r)],outline=c,width=lw//1)
    r=0.07; d.ellipse([N*(0.5-r),N*(0.5-r),N*(0.5+r),N*(0.5+r)],fill=c)
def ic_hand(d,N,lw,c):  # pause/hold
    d.rounded_rectangle([N*0.28,N*0.2,N*0.42,N*0.8],radius=N*0.03,fill=c); d.rounded_rectangle([N*0.58,N*0.2,N*0.72,N*0.8],radius=N*0.03,fill=c)
def ic_dollar(d,N,lw,c):
    r=N*0.36; d.ellipse([N*0.5-r,N*0.5-r,N*0.5+r,N*0.5+r],outline=c,width=lw)
    d.arc([N*0.36,N*0.28,N*0.64,N*0.52],90,330,fill=c,width=lw//1)
    d.arc([N*0.36,N*0.48,N*0.64,N*0.72],270,510-360+360,fill=c,width=lw//1)
    d.line([N*0.5,N*0.2,N*0.5,N*0.8],fill=c,width=lw//2)
def ic_chart(d,N,lw,c):
    for x,h in [(0.2,0.3),(0.42,0.5),(0.64,0.68)]: d.rectangle([N*x,N*(0.84-h),N*(x+0.16),N*0.84],fill=c)
    d.line([N*0.12,N*0.88,N*0.9,N*0.88],fill=c,width=lw//2)

for n,f in [('capsule',ic_capsule),('pin',ic_pin),('layers',ic_layers),('bottle',ic_bottle),('trend',ic_trend),('truck',ic_truck),('return',ic_return),('bulb',ic_bulb),('clip',ic_clip),('search',ic_search),('target',ic_target),('hold',ic_hand),('dollar',ic_dollar),('chart',ic_chart)]:
    icon(n,f)

# ---------- hero illustration ----------
def hero(w,h,name,seed=4,chart=True):
    random.seed(seed)
    im=canvas(w,h,NAVY+(255,)); d=ImageDraw.Draw(im,'RGBA')
    # soft glows
    glow=Image.new('RGBA',im.size,(0,0,0,0)); gd=ImageDraw.Draw(glow)
    for (x,y,r,c) in [(0.75,0.25,0.45,TEAL+(90,)),(0.15,0.85,0.4,TEAL+(60,)),(0.95,0.95,0.3,ORANGE+(40,))]:
        gd.ellipse([w*S*(x)-h*S*r,h*S*y-h*S*r,w*S*x+h*S*r,h*S*y+h*S*r],fill=c)
    glow=glow.filter(ImageFilter.GaussianBlur(h*S*0.12)); im=Image.alpha_composite(im,glow); d=ImageDraw.Draw(im,'RGBA')
    lay=Image.new('RGBA',im.size,(0,0,0,0)); d=ImageDraw.Draw(lay)
    # dot grid
    for gx in range(0,w*S,int(28*S)):
        for gy in range(0,h*S,int(28*S)):
            d.ellipse([gx-2*S,gy-2*S,gx+2*S,gy+2*S],fill=(255,255,255,22))
    # molecule network
    nodes=[(random.uniform(0.08,0.92)*w*S,random.uniform(0.08,0.5)*h*S) for _ in range(9)]
    for i,a in enumerate(nodes):
        for b in nodes[i+1:]:
            if math.dist(a,b)<0.2*w*S: d.line([a,b],fill=(185,217,214,70),width=int(2.2*S))
    for a in nodes:
        r=random.choice([5,7,9])*S; d.ellipse([a[0]-r,a[1]-r,a[0]+r,a[1]+r],fill=(185,217,214,150),outline=WHITE+(200,),width=int(1.5*S))
    # rising chart sketch
    if chart:
        base=h*S*0.9; xs=[0.06,0.22,0.38,0.54,0.7,0.86]; hs=[0.16,0.24,0.2,0.3,0.36,0.46]
        bw=w*S*0.09
        for x,hh in zip(xs,hs):
            d.rounded_rectangle([w*S*x,base-h*S*hh,w*S*x+bw,base],radius=int(6*S),fill=(255,255,255,30),outline=(255,255,255,70),width=int(1.5*S))
        pts=[(w*S*x+bw/2,base-h*S*hh-14*S) for x,hh in zip(xs,hs)]
        d.line(pts,fill=ORANGE+(255,),width=int(5*S),joint='curve')
        for p in pts: d.ellipse([p[0]-8*S,p[1]-8*S,p[0]+8*S,p[1]+8*S],fill=ORANGE+(255,),outline=NAVY+(255,),width=int(2.5*S))
    im=Image.alpha_composite(im,lay); lay=Image.new('RGBA',im.size,(0,0,0,0)); d=ImageDraw.Draw(lay)
    # pills scattered
    PILLS=[(0.2,0.3,150,-35,TEAL,WHITE),(0.78,0.58,190,25,ORANGE,WHITE),(0.55,0.18,120,60,WHITE,MINT),(0.7,0.3,110,-60,TEAL,MINT),(0.12,0.56,130,15,WHITE,TEAL)]
    for (x,y,L,ang,c1,c2) in PILLS:
        # shadow
        capsule(d,w*S*x+6*S,h*S*y+8*S,L*S,L*S*0.36,ang,(0,0,0,70),(0,0,0,70))
        # highlight
    shadow=lay.filter(ImageFilter.GaussianBlur(5*S)); im=Image.alpha_composite(im,shadow); d=ImageDraw.Draw(im)
    for (x,y,L,ang,c1,c2) in PILLS:
        capsule(d,w*S*x,h*S*y,L*S,L*S*0.36,ang,c1+(255,),c2+(255,))
    for (x,y,r,c) in [(0.1,0.12,30,WHITE),(0.66,0.42,26,MINT),(0.45,0.42,22,ORANGE),(0.93,0.42,24,WHITE),(0.07,0.5,20,TEAL)]:
        cx,cy=w*S*x,h*S*y; rr_=r*S
        tablet(d,cx,cy,rr_,c+(255,),NAVY+(120,))
    # medical cross badge
    cx,cy,r=(w*S*0.88,h*S*0.12,46*S) if chart else (w*S*0.86,h*S*0.78,46*S)
    d.rounded_rectangle([cx-r,cy-r,cx+r,cy+r],radius=int(16*S),fill=WHITE+(240,))
    a=r*0.55; t=r*0.2
    d.rectangle([cx-t,cy-a,cx+t,cy+a],fill=TEAL); d.rectangle([cx-a,cy-t,cx+a,cy+t],fill=TEAL)
    save(im,name,w,h)

hero(1300,1500,'hero_title.png')
hero(1600,600,'hero_wide.png',seed=9,chart=False)
hero(1300,1500,'hero_end.png',seed=13)
print('done')
hero(2640,240,'hero_strip.png',seed=21,chart=False)
