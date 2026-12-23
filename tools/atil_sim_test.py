import datetime, openpyxl, sys
sys.path.insert(0,'.')
from simtest import ekle, al
TT="301 302 303 304 305 306 351 352 641 642 643 644 645 646".split()
STO_OUT=("351","641","643","645")
def sinif(itu):
    if itu in ("101","105","501","561"): return "G"
    if itu in ("102","106","502","562"): return "GI"
    if itu in "201 202 221 222 241 242 261 262 281 282 291 292 551 552 553 554 555 556 601 602".split(): return "S"
    if itu in TT: return "T"
    return "X"
def havuz_al(h,q,t,hedef):
    # h: list (cikis tarihi, katman tarihi, miktar) FIFO; 60 gunden eski kayitlar duser
    top=0
    while h and h[0][0]<t-60: h.pop(0)
    while q>1e-7 and h:
        it,lt,m=h[0]; a=min(m,q)
        if m-a>1e-7: h[0]=(it,lt,m-a)
        else: h.pop(0)
        if hedef is not None: ekle(hedef,lt,a)
        q-=a; top+=a
    return top
ERKEN=True
def eslestir(hareket):
    # her nakil satiri (bos depo, +) icin 60 gun icinde ayni UY'de 101 aranir; karsiligi olmayan kisim UY ici nakil sayilir
    acik={}; esz={}
    for n,(uy,mal,t,q,itu,dp,dg) in enumerate(hareket):
        if not dp and itu in STO_OUT and q>0: acik.setdefault((uy,mal),[]).append([n,t,q])
    for n,(uy,mal,t,q,itu,dp,dg) in enumerate(hareket):
        if itu=="101" and q>0 and dp:
            L=acik.get((uy,mal),[]); r=q
            for e in L:
                if r<=1e-7: break
                if e[2]>1e-7 and e[1]<=t and (t-e[1]).days<=60:
                    x=min(e[2],r); e[2]-=x; r-=x
    for L in acik.values():
        for n,t,q in L:
            if q>1e-7: esz[n]=q
    return esz
def simule(stok, hareket, kapsam, s_old=False, t_old=False, fix=True):
    net={}; gunler={}; sonPoz={}
    esz=eslestir(hareket) if fix else {}
    ek=[]
    for n,x in enumerate(hareket):
        if n in esz:
            uy,mal,t,q,itu,dp,dg=x
            if q-esz[n]>1e-7: ek.append((n,(uy,mal,t,q-esz[n],itu,dp,dg),False))
            ek.append((n,(uy,mal,t,esz[n],itu,"*UYICI*",dg),True))
        else: ek.append((n,x,False))
    for n,(x,uyici) in enumerate([(x,u) for _,x,u in ek]):
        uy,mal,t,q,itu,dp,dg=x
        s=sinif(itu)
        if s=="X": continue
        ic=True if uyici else kapsam(uy,dp,dg); k=(uy,mal); tr=(not dp and itu in STO_OUT and q>0)
        if ic:
            net[k]=net.get(k,0)+q
            if q>0: sonPoz[k]=max(sonPoz.get(k,0),t.toordinal())
        elif not (tr or (dp and q>0 and (itu=="101" or s=="T"))): continue
        if tr: f=0
        elif q>0 and s!="T": f=1
        elif q<0 and s=="T": f=2
        elif q>0: f=3
        else: f=4
        gunler.setdefault(t.toordinal(),[]).append((f,n,k,mal,uy,t.toordinal(),q,s,itu,ic,tr))
    mev=dict(stok)
    for k in net: mev.setdefault(k,0)
    kat={k:[] for k in mev}; tuk={}; havuz={}; bekleyen={}
    for k in mev:
        q0=mev[k]-net.get(k,0)
        if q0>1e-7: ekle(kat[k],0,q0)
    for g in sorted(gunler):
        ev=sorted(gunler[g]); sto3=[]
        def flush():
            for k_,mal_,t_,q_,ic_ in sto3:
                tmp=[]; a=havuz_al(havuz.setdefault(mal_,[]),q_,t_,tmp if ic_ else None)
                if ic_:
                    for y in tmp: ekle(kat.setdefault(k_,[]),*y)
                    ekle(kat[k_],0 if t_old else t_,q_-a)
            sto3.clear()
        for f,n,k,mal,uy,t,q,s,itu,ic,tr in ev:
            if f==4 and ERKEN and sto3: flush()
            c=kat.setdefault(k,[])
            if tr:
                bekleyen.setdefault((mal,uy),[]).append([t,q]); continue
            if f==1:
                a=0
                if itu=="101":
                    b=bekleyen.get((mal,uy),[])
                    while b and b[0][0]<t-60: b.pop(0)
                    while b and a<q-1e-7:
                        x=min(b[0][1],q-a); a+=x; b[0][1]-=x
                        if b[0][1]<=1e-7: b.pop(0)
                if a>1e-7: sto3.append((k,mal,t,a,ic))
                if not ic: continue
                r=q-a
                if r<=1e-7: continue
                if s=="G": ekle(c,t,r)
                elif s=="S":
                    tmp=[]; x=al(tuk.setdefault(k,[]),r,True,tmp)
                    for y in tmp: ekle(c,*y)
                    ekle(c,0 if s_old else t,r-x)
                else: ekle(c,t,r)
            elif f==2:
                if not ic: continue
                tmp=[]; al(c,-q,True,tmp)
                for lt,m in tmp: havuz.setdefault(mal,[]).append((t,lt,m))
            elif f==3:
                sto3.append((k,mal,t,q,ic))
            else:
                if not ic: continue
                if s=="S": al(c,-q,True,tuk.setdefault(k,[]))
                else: al(c,-q,False,None)
        # nakil girisleri: gunun cikislarindan sonra
        flush()
        # gun sonu: f4 cikislar sto3'ten once islendiyse eksik kalmis olabilir -> ertele yok (basit)
    out={}
    for k,st in mev.items():
        if st>1e-7:
            c=kat[k]; top=sum(m for _,m in c)
            if top>st+5e-4: al(c,top-st,False,None)
            elif top<st-5e-4: ekle(c,sonPoz.get(k,0),st-top)
            out[k]=([(datetime.date.fromordinal(t),round(m,3)) for t,m in c if t>=1], sum(m for t,m in c if t<1))
    return out
