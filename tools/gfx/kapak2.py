import sys; sys.path.insert(0,'.')
import numpy as np
from PIL import Image, ImageDraw, ImageFilter
from yazi import *
im=Image.open('../rev5/g/GORSELLER/KAPAK/AKSORA_ILCE_BANT.jpg').convert('RGB')
A=np.asarray(im).astype(float)
B=A.copy()
def doldur(y1,y2,xa,xb):
    L=B[y1:y2,xa].copy(); R=B[y1:y2,xb].copy()
    for x in range(xa+1,xb):
        w=(x-xa)/(xb-xa); B[y1:y2,x]=L*(1-w)+R*w
# ---- beyaz serit ----
WY1,WY2=676,804
wb=[140,362,668,975,1262,1545]          # bolme cizgileri (ic sinirlar)
for i in range(5):
    xa=wb[i]+(0 if i==0 else 9); xb=wb[i+1]-(0 if i==4 else 9)
    doldur(WY1,WY2,xa,xb)
# ---- koyu serit ----
DY1,DY2=842,922
db=[70,291,562,768,1044,1316,1620]
for i in range(1,5):
    xa=db[i]+6; xb=db[i+1]-6
    doldur(DY1,DY2,xa,xb)
bg=B.copy()
def maske(bx,koyu_zemin,esik1,esik2):
    x1,y1,x2,y2=bx
    o=A[y1:y2,x1:x2]; z=bg[y1:y2,x1:x2]
    d=np.abs(o-z).max(axis=2)
    a=np.clip((d-esik1)/(esik2-esik1),0,1)
    return o,a
def yapistir(o,a,x,y):
    h,w=a.shape
    reg=B[y:y+h,x:x+w]
    B[y:y+h,x:x+w]=reg*(1-a[...,None])+o*a[...,None]
# beyaz serit ikonlari (orijinal): kutular, buyutec, depo, ISG, rapor
ik_w={'kup':(200,682,280,750),'buyutec':(478,682,552,752),'depo':(778,682,862,750),'rapor':(1370,682,1440,752)}
# koyu serit ikonlari
ik_d={'direk_kule':(100,845,158,920),'trafo':(334,845,398,920),'direk':(596,845,646,920),'kablo':(800,845,872,920),'kask':(1357,845,1418,920)}
B=bg.copy()
# yeni beyaz serit: STOK TAKIBI, IHTIYAC BUL, HIZLI ARAMA, ANALIZ VE RAPORLAMA, SERI NUMARALI MALZEME TAKIBI
merk=[(wb[i]+wb[i+1])/2 for i in range(5)]
merk[0]=233; merk[4]=1405
sira=['kup','depo','buyutec','rapor',None]
for i,k in enumerate(sira):
    if k is None: continue
    o,a=maske(ik_w[k],False,22,70)
    h,w=a.shape
    yapistir(o,a,int(merk[i]-w/2),748-h)
img=Image.fromarray(np.clip(B,0,255).astype('uint8'))
d=ImageDraw.Draw(img)
# barkod ikonu (lacivert + yesil), 64x66
NAVY=(31,58,120); GRN=(46,160,67)
cx=merk[4]; x0=int(cx-34); y0=684
d.rounded_rectangle((x0,y0,x0+68,y0+56),radius=7,outline=NAVY,width=4)
bars=[3,2,4,2,3,5,2,3,2,4,3,2]
x=x0+9
for i,bw in enumerate(bars):
    if x+bw>x0+59: break
    d.rectangle((x,y0+10,x+bw-1,y0+38),fill=NAVY)
    x+=bw+2
d.rectangle((x0+9,y0+43,x0+59,y0+47),fill=GRN)
d.ellipse((x0+50,y0+44,x0+72,y0+66),fill=(255,255,255),outline=GRN,width=3)
d.line((x0+56,y0+55,x0+60,y0+60,x0+67,y0+50),fill=GRN,width=3)
# etiketler (beyaz serit)
lab=[('STOK','TAKİBİ'),('İHTİYAÇ','BUL'),('HIZLI','ARAMA'),('ANALİZ VE','RAPORLAMA'),('SERİ NUMARALI','MALZEME TAKİBİ')]
# renk: orijinal etiket lacivert
lr=A[757:797,180:290]; m=lr.min(axis=2)<120
LCOL=tuple(int(v) for v in lr[m].mean(axis=0)); print('etiket rengi',LCOL)
for i,(l1,l2) in enumerate(lab):
    for j,t in enumerate((l1,l2)):
        boy=20; iz=1.6
        gw=genislik(t,'poppins',600,boy,iz)
        yaz(d,(merk[i]-gw/2,752+j*23),t,'poppins',600,boy,LCOL,iz)
B=np.asarray(img).astype(float)
# koyu serit: DAGITIM SEBEKESI, KABLO VE EKIPMANLAR, SEBEKE MALZEMELERI, PANO HUCRE VE TRAFOLAR, DIREK VE HATLAR, ISG MALZEMELERI
dlab=[('DAĞITIM','ŞEBEKESİ'),('KABLO VE','EKİPMANLAR'),('ŞEBEKE','MALZEMELERİ'),('PANO, HÜCRE','VE TRAFOLAR'),('DİREK VE','HATLAR'),('İSG','MALZEMELERİ')]
dsira=['direk_kule','kablo',None,'trafo','direk','kask']
dmerk=[(db[i]+db[i+1])/2 for i in range(6)]
dmerk[0]=176; dmerk[5]=1455; dmerk[2]-=8
lr=A[858:900,178:246]; m=lr.max(axis=2)>200
DCOL=tuple(int(v) for v in lr[m].mean(axis=0)); print('koyu etiket rengi',DCOL)
img=Image.fromarray(np.clip(B,0,255).astype('uint8')); d=ImageDraw.Draw(img)
for i,(l1,l2) in enumerate(dlab):
    if i in (0,5): continue
    boy=15; iz=1.4
    gap=22 if i!=2 else 14
    tw=max(genislik(l1,'poppins',600,boy,iz),genislik(l2,'poppins',600,boy,iz))
    if dsira[i]: 
        x1,y1,x2,y2=ik_d[dsira[i]]; iw=x2-x1
    else: iw=40
    top=iw+gap+tw
    gx=int(dmerk[i]-top/2)
    if dsira[i]:
        B=np.asarray(img).astype(float)
        o,a=maske(ik_d[dsira[i]],True,25,80)
        yapistir(o,a,gx,ik_d[dsira[i]][1])
        img=Image.fromarray(np.clip(B,0,255).astype('uint8')); d=ImageDraw.Draw(img)
    else:
        # izolator zinciri ikonu (beyaz cizgi)
        W=(240,244,248); cx=gx+20
        d.line((cx,850,cx,862),fill=W,width=3)
        for k in range(4):
            yy=862+k*12
            d.ellipse((cx-17,yy,cx+17,yy+8),outline=W,width=3)
            d.line((cx,yy+8,cx,yy+12),fill=W,width=3)
        d.line((cx-12,914,cx+12,914),fill=W,width=3)
    tx=gx+iw+gap
    yaz(d,(tx,862),l1,'poppins',600,boy,DCOL,iz)
    yaz(d,(tx,884),l2,'poppins',600,boy,DCOL,iz)
img.save('../img/AKSORA_SEBEKE_BANT.jpg',quality=93)
img.crop((0,640,1670,941)).save('../img/kapak_yeni_alt.png')
