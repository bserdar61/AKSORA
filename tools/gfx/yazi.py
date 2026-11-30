from PIL import ImageFont, ImageDraw
F='/tmp/claude-0/-home-user-AKSORA/c7182da7-938d-5ecc-99df-e1c470f6ccce/scratchpad/fonts/package/files/'
LAT=set(range(0,256))|{0x131,0x152,0x153,0x2c6,0x2da,0x2dc,0x20ac,0x2122}|set(range(0x2000,0x2070))
_c={}
def font(aile,agirlik,boy,ext):
    k=(aile,agirlik,boy,ext)
    if k not in _c: _c[k]=ImageFont.truetype(F+f'{aile}-{"latin-ext" if ext else "latin"}-{agirlik}-normal.woff',boy)
    return _c[k]
def parcalar(metin):
    out=[]
    for ch in metin:
        ext = ord(ch) not in LAT
        if out and out[-1][1]==ext: out[-1][0]+=ch
        else: out.append([ch,ext])
    return out
def genislik(metin,aile,agirlik,boy,izleme=0):
    return sum(font(aile,agirlik,boy,e).getlength(p) for p,e in parcalar(metin)) + izleme*max(0,len(metin)-1)
def yaz(draw,xy,metin,aile,agirlik,boy,renk,izleme=0):
    x,y=xy
    for p,e in parcalar(metin):
        f=font(aile,agirlik,boy,e)
        if izleme:
            for ch in p:
                draw.text((x,y),ch,font=f,fill=renk); x+=f.getlength(ch)+izleme
        else:
            draw.text((x,y),p,font=f,fill=renk); x+=f.getlength(p)
    return x
