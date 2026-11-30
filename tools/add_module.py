# Var olan vbaProject.bin'e yeni standart modul kaydi ekler (dir + PROJECT + PROJECTwm + bos modul akisi).
# Kullanim: add_module.py <giris.bin> <cikis.bin> <yeni modul adi> <sablon standart modul adi>
# Modul kaynagi sonra vbakod.py derle ile raw/<ad>.txt'den yazilir. cfb.py sozluk agaci (oku / write) arayuzu.
import sys, os, struct
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import ovba, vbadir, cfb

src, out, ad, sablon = sys.argv[1:5]
kok = cfb.oku(src)
vba = next(c for c in kok['cocuk'] if c['ad'] == 'VBA')
akis = {c['ad']: c for c in vba['cocuk']}
recs = vbadir.parse(ovba.decompress(akis['dir']['veri']))
names = [dt.decode('cp1254') for r, dt in recs if r == 0x19]
assert ad not in names, 'modul zaten var'
i = next(k for k, (r, dt) in enumerate(recs) if r == 0x19 and dt.decode('cp1254') == sablon)
j = i
while recs[j][0] != 0x2B:
    j += 1
blok = [[r, dt] for r, dt in recs[i:j + 1]]
ab = ad.encode('cp1254'); au = ad.encode('utf-16le')
for b in blok:
    if b[0] in (0x19, 0x1A):
        b[1] = ab
    elif b[0] in (0x47, 0x32):
        b[1] = au
    elif b[0] == 0x31:
        b[1] = struct.pack('<I', 0)
    elif b[0] == 0x2C:
        b[1] = struct.pack('<H', 0xFFFF)
assert any(b[0] == 0x21 for b in blok), 'sablon standart modul degil'
son = max(k for k, (r, dt) in enumerate(recs) if r == 0x2B)
recs = [list(x) for x in recs[:son + 1]] + blok + [list(x) for x in recs[son + 1:]]
k = next(k for k, (r, dt) in enumerate(recs) if r == 0x0F)
recs[k][1] = struct.pack('<H', struct.unpack('<H', recs[k][1])[0] + 1)
akis['dir']['veri'] = ovba.compress(vbadir.build(recs))
# PROJECT: Module= satiri
p = akis['PROJECT']['veri'] if 'PROJECT' in akis else None
proj = next(c for c in kok['cocuk'] if c['ad'] == 'PROJECT')
lines = proj['veri'].split(b'\r\n')
last = max(n for n, l in enumerate(lines) if l.startswith(b'Module='))
lines.insert(last + 1, b'Module=' + ab)
proj['veri'] = b'\r\n'.join(lines)
# PROJECTwm: ad + unicode ad
wm = next(c for c in kok['cocuk'] if c['ad'] == 'PROJECTwm')
w = wm['veri']
assert w.endswith(b'\x00\x00')
wm['veri'] = w[:-2] + ab + b'\x00' + au + b'\x00\x00' + b'\x00\x00'
# Bos modul akisi (kaynak derlemede yazilir)
vba['cocuk'].append({'ad': ad, 'clsid': b'\x00' * 16, 'veri': ovba.compress(('Attribute VB_Name = "' + ad + '"\r\n').encode('cp1254'))})
vba['cocuk'] = [c for c in vba['cocuk'] if not c['ad'].startswith('__SRP_')]
akis['_VBA_PROJECT']['veri'] = struct.pack('<HHBH', 0x61CC, 0xFFFF, 0, 3)
cfb.write(kok, out)
print('eklendi', ad, 'modul sayisi', len(names) + 1)
