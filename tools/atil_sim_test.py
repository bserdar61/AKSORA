import datetime
def sinif(itu):
    if itu in ("101","105","501","561"): return "G"
    if itu in ("102","106","502","562"): return "GI"
    if itu in "201 202 221 222 241 242 261 262 281 282 291 292 551 552 553 554 555 556 601 602".split(): return "S"
    if itu in ("301 302 303 304 305 306 309 310 311 312 313 314 315 316 321 322 323 324 325 326 331 332 333 334 335 336 341 342 343 344 349 350 351 352 411 412 413 414 415 416 641 642 643 644 645 646").split(): return "T"
    return "D"
def ekle(c,t,q):
    if q<=1e-7: return
    for i in range(len(c)-1,-1,-1):
        if c[i][0]==t: c[i]=(t,c[i][1]+q); return
        if c[i][0]<t: c.insert(i+1,(t,q)); return
    c.insert(0,(t,q))
def al(c,q,eskiden,alinan):
    top=0
    while q>1e-7 and c:
        i=0 if eskiden else len(c)-1
        t,m=c[i]; a=min(m,q); c.pop(i)
        if m-a>1e-7: c.insert(0 if eskiden else len(c),(t,m-a))
        if alinan is not None: ekle(alinan,t,a)
        q-=a; top+=a
    return top
def simule(stok, hareket, kapsam=lambda dp: bool(dp)):
    # stok: {(uy,mal):q}; hareket: list (uy,mal,tarih,q,itu,depo)
    net={}; ev=[]
    for n,(uy,mal,t,q,itu,dp) in enumerate(hareket):
        if not kapsam(dp): continue
        k=(uy,mal); net[k]=net.get(k,0)+q; s=sinif(itu)
        faz=0 if (s=="T" and q<0) else 1 if q<0 else 2 if s=="G" else 3 if s=="T" else 4
        ev.append(((t.toordinal(),faz,n),k,mal,t.toordinal(),q,s,itu))
    ev.sort()
    mev=dict(stok)
    for k in net: mev.setdefault(k,0)
    kat={k:[] for k in mev}; havuz={}; tuk={}
    for k in mev:
        q0=mev[k]-net.get(k,0)
        if q0>1e-7: ekle(kat[k],0,q0)
    for _,k,mal,t,q,s,itu in ev:
        c=kat[k]
        if s in("G","GI"):
            if q>0:
                a=0
                if itu=="101" and mal in havuz:
                    tmp=[]; a=al(havuz[mal],q,True,tmp)
                    for x in tmp: ekle(c,*x)
                ekle(c,t,q-a)
            else: al(c,-q,False,None)
        elif s=="S":
            if q<0: al(c,-q,True,tuk.setdefault(k,[]))
            else:
                tmp=[]; a=al(tuk.setdefault(k,[]),q,True,tmp)
                for x in tmp: ekle(c,*x)
                ekle(c,0,q-a)
        elif s=="T":
            if q<0: al(c,-q,True,havuz.setdefault(mal,[]))
            else:
                tmp=[]; a=al(havuz.setdefault(mal,[]),q,True,tmp)
                for x in tmp: ekle(c,*x)
                ekle(c,0,q-a)
        else:
            if q<0: al(c,-q,False,None)
            else: ekle(c,0,q)
    out={}
    for k,st in mev.items():
        if st>1e-7:
            c=kat[k]; top=sum(m for _,m in c)
            if top>st+5e-4: al(c,top-st,False,None)
            elif top<st-5e-4: ekle(c,0,st-top)
            out[k]=([(datetime.date.fromordinal(t),m) for t,m in c if t>=1], sum(m for t,m in c if t<1))
    return out
D=datetime.date
# 1) Rize trafo: 24 ay once 5 adet eski; depolar arasi 351->101 nakiller, 261 sarf, 262 iade; yeni satin alma yok
h=[('7151','T',D(2025,10,7),-2,'351','D002'),('7151','T',D(2025,10,7),2,'101','D006'),
   ('7151','T',D(2026,8,10),-1,'351','D011'),('7151','T',D(2026,8,10),1,'101','D006'),
   ('7151','T',D(2026,8,17),-1,'261','K011'),('7151','T',D(2026,10,19),1,'262','K015'),('7151','T',D(2026,10,19),-1,'261','K015'),
   ('7151','T',D(2026,12,15),-1,'261','K011')]
print('trafo',simule({('7151','T'):3},h))
# 2) atil Artvin'den Trabzon'a 301 ile 10 adet; Trabzon'da 3 sarf
h=[('7155','X',D(2026,5,1),-10,'301','D001'),('7152','X',D(2026,5,1),10,'301','D001'),('7152','X',D(2026,7,1),-3,'261','D001')]
print('transfer',simule({('7155','X'):0,('7152','X'):7},h))
# 3) gercek satin alma 101 (havuz bos) + sarf en eskiden
h=[('7151','Y',D(2025,6,1),100,'101','D001'),('7151','Y',D(2026,3,1),-30,'261','D001')]
print('satinalma',simule({('7151','Y'):120},h))   # baslangic 50 eski -> sarf 30 eskiden -> 20 eski + 100 yeni
