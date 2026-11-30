import sys; sys.path.insert(0,'.')
from yazi import *
from PIL import Image, ImageDraw, ImageFilter
import numpy as np
im=Image.open('../rev5/g/GORSELLER/BANNER/AKSORA_ILCE_PANEL_BANTLARI.jpg').convert('RGB')
a=np.asarray(im).astype(float)
sinir=[0,149,297,448,597,742]
iller=['Giresun','Trabzon','Rize','Gümüşhane','Artvin']
alt=[(123,143,653,1257),(270,290,638,1273),(418,440,677,1243),(570,591,638,1285),(718,740,671,1256)]
# metin rengi: eski yazinin parlak pikselleri
y0,y1,x0,x1=alt[0]; reg=a[y0:y1+1,x0:x1+1]; m=reg.min(axis=2)>200
renk=tuple(int(v) for v in reg[m].mean(axis=0)); print('renk',renk)
b=a.copy()
for i,(t,bo,xa,xb) in enumerate(alt):
    lim=sinir[i+1]-1
    ya=t-4; yb=min(bo+4,lim)
    xa-=10; xb+=10
    usta=b[ya,xa:xb+1]; alta=b[yb,xa:xb+1]
    if bo+4>lim: alta=usta
    for y in range(ya+1, (yb if bo+4<=lim else lim+1)):
        w=(y-ya)/max(1,(yb-ya))
        b[y,xa:xb+1]=usta*(1-w)+alta*w
    # yatay hafif yumusatma (seritler olmasin)
    blk=Image.fromarray(b[ya:min(yb,lim)+1,xa-3:xb+4].astype('uint8')).filter(ImageFilter.GaussianBlur(1.2))
    b[ya:min(yb,lim)+1,xa-3:xb+4]=np.asarray(blk)
out=Image.fromarray(np.clip(b,0,255).astype('uint8'))
d=ImageDraw.Draw(out)
for i,(t,bo,xa,xb) in enumerate(alt):
    metin=f'{iller[i]} İl Müdürlüğü  •  Şebeke Operasyonları Yönetimi  •  v3.0'
    boy=20; iz=0.5
    gw=genislik(metin,'poppins',400,boy,iz)
    cx=(xa+xb)/2
    # ust hizasi: gecici cizimde maske ust sinirini bul
    tmp=Image.new('L',(int(gw)+40,80),0); td=ImageDraw.Draw(tmp)
    yaz(td,(10,20),metin,'poppins',400,boy,255,iz); bb=tmp.getbbox()
    yaz(d,(cx-gw/2, t-(bb[1]-20)),metin,'poppins',400,boy,renk,iz)
out.save('../img/sebeke_panel_bantlari.jpg',quality=93)
out.crop((0,0,2120,300)).save('../img/sebeke_panel_ust.png')
out.crop((0,440,2120,742)).save('../img/sebeke_panel_alt.png')
