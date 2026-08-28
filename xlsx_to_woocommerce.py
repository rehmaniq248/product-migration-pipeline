"""
Convert a supplier catalog workbook (rnd2026.xlsx: LADIES / MENS / KIDS /
PIJAMAS sheets) into a WooCommerce product import CSV — variable products with
Color/Size attributes, one variation row per color, size-run meta, and a report
of missing prices / no-color products.

Usage:
    python3 xlsx_to_woocommerce.py [input.xlsx] [output.csv] [report.txt]
Defaults: rnd2026.xlsx -> woocommerce_import.csv (+ woocommerce_import_report.txt)

Note: the source workbook (rnd2026.xlsx) is proprietary and not included in
this repo. See data/sample_woocommerce_import.csv for an example of the output.
"""
import openpyxl, re, csv, sys
from collections import OrderedDict, Counter

IN_XLSX  = sys.argv[1] if len(sys.argv) > 1 else 'rnd2026.xlsx'
OUT_CSV  = sys.argv[2] if len(sys.argv) > 2 else 'woocommerce_import.csv'
OUT_REP  = sys.argv[3] if len(sys.argv) > 3 else 'woocommerce_import_report.txt'
wb=openpyxl.load_workbook(IN_XLSX, read_only=True, data_only=True)
CFG={
 'LADIES': dict(desc=3, style=4, color=5, size=6, sizecols=(7,11), pcs=12, p1=17, p5=18, gender="Women's", cat="Women"),
 'MENS':   dict(desc=3, style=4, color=5, size=6, sizecols=(7,11), pcs=12, p1=17, p5=18, gender="Men's",   cat="Men"),
 'KIDS':   dict(desc=2, style=3, color=4, size=5, sizecols=(6,19), pcs=20, p1=25, p5=26, gender=None,      cat=None),
}
HEADERS={'IMAGE','PHOTO','DESCRIPTION','STYLE #','STYLE#','COLOR','SIZE','PCS/CASE','EZUN','PCS',
 'CASES','TOTAL PCS','PRICE','AVAILABILITY','FOB','ETD','BUYER','PLUS SIZE'}
def val(ws,r,c):
    v=ws.cell(r,c).value
    if v is None: return ''
    s=str(v).strip()
    return '' if s in ('#VALUE!','None') else s
def is_header(s): 
    u=s.upper()
    return u in HEADERS or '26FW' in u or 'PIJAMAS' in u or u.startswith('STYLE')
COLORMAP={'BLK':'Black','NVY':'Navy','CHAR':'Charcoal','H.CHAR':'Heather Charcoal','GY':'Gray','GRY':'Gray',
 'BURG':'Burgundy','BRN':'Brown','IVRY':'Ivory','IVORY':'Ivory','WHT':'White','H.GREY':'Heather Gray','H.GRAY':'Heather Gray'}
def _one(c):
    c=re.sub(r'\(.*?\)',' ',c)
    c=re.sub(r'\s*#\s*\d+','',c); c=re.sub(r'\bNO\.?\s*\d+','',c,flags=re.I); c=c.strip()
    if not c: return ''
    if c.upper() in COLORMAP: return COLORMAP[c.upper()]
    c=re.sub(r'^H\.\s*','Heather ',c,flags=re.I)
    return ' '.join(w.capitalize() for w in c.split())
def clean_color(c): return '/'.join(x for x in (_one(p) for p in str(c).split('/') if p.strip()) if x)
def slug(s): return re.sub(r'[^a-z0-9]+','-',s.lower()).strip('-')
def titlecase(s):
    s=re.sub(r'^(LADIES|MENS|MEN|KIDS|BOYS|GIRLS|WOMENS|WOMEN)\b','',s,flags=re.I).strip()
    return ' '.join(w if re.search(r'\d',w) else w.capitalize() for w in s.split())

def run_label(sz): return 'One Size' if (not sz or 'ONE SIZE' in sz.upper()) else sz.strip()
def parse_sheet(name):
    ws=wb[name]; cfg=CFG[name]; prods=OrderedDict(); cur=None
    for r in range(3, ws.max_row+1):
        rawstyle=val(ws,r,cfg['style']); desc=val(ws,r,cfg['desc']); color=val(ws,r,cfg['color'])
        size=val(ws,r,cfg['size']); pcs=val(ws,r,cfg['pcs'])
        if is_header(rawstyle) or is_header(desc): continue
        a,b=cfg['sizecols']; ratio='-'.join(val(ws,r,c) for c in range(a,b+1) if val(ws,r,c))
        style=rawstyle; mens_colors=[]
        if rawstyle:
            parts=re.split(r'[\s\n\t]+', rawstyle, maxsplit=1)
            style=parts[0]
            if name=='MENS' and len(parts)>1:
                mens_colors=[_one(x) for x in parts[1].split('/') if x.strip()]
        if style:
            if style not in prods:
                prods[style]=dict(sheet=name,style=style,desc=desc or style,colors=[],runs=[],
                                  p1=val(ws,r,cfg['p1']),p5=val(ws,r,cfg['p5']))
            cur=prods[style]
            if desc and (cur['desc']==style): cur['desc']=desc
            if not cur['p1'] and val(ws,r,cfg['p1']): cur['p1']=val(ws,r,cfg['p1'])
        if cur is None: continue
        if color: cur['colors'].append(clean_color(color))
        cur['colors'].extend(mens_colors)
        if size or ratio:
            lbl=run_label(size)
            key=(lbl,ratio)
            ex=next((i for i,(s2,r2,_) in enumerate(cur['runs']) if (run_label(s2),r2)==key),None)
            if ex is None: cur['runs'].append((size.strip() or 'One Size', ratio, pcs))
            elif pcs and not cur['runs'][ex][2]:
                old=cur['runs'][ex]; cur['runs'][ex]=(old[0],old[1],pcs)
    # dedupe colors
    for p in prods.values():
        seen=set(); cc=[]
        for c in p['colors']:
            if c and c.lower() not in seen: seen.add(c.lower()); cc.append(c)
        p['colors']=cc
    return list(prods.values())

def gender_cat_kids(style):
    u=style.upper()
    if u.startswith('RG') or u.startswith('G'): return "Girls'","Girls"
    return "Boys'","Boys"
def run_label(sz): return 'One Size' if (not sz or 'ONE SIZE' in sz.upper()) else sz
def short_desc(p):
    parts=[]
    for sz,ratio,pcs in p['runs']:
        lbl=run_label(sz)
        if lbl=='One Size' or not ratio: parts.append(lbl)
        else: parts.append("%s (Ratio %s)"%(sz,ratio))
    pcs=p['runs'][0][2] if p['runs'] else ''
    if not parts: return "Case: %s units, one color in assorted sizes."%pcs
    if parts==['One Size']:
        return "Case: %s units, one color in assorted sizes. One size."%pcs
    return "Case: %s units, one color in assorted sizes. Available in Sizes: %s."%(pcs, ', '.join(parts))
def size_runs_field(p):
    lines=[]
    for sz,ratio,pcs in p['runs']:
        lines.append("%s | %s | %s |  | "%(run_label(sz), ratio, pcs))
    return "\n".join(lines) if lines else "One Size |  |  |  | "

allprods=[]; flags=[]
for name in ('LADIES','MENS','KIDS'):
    for p in parse_sheet(name):
        cfg=CFG[name]
        if name=='KIDS':
            gpref,cat=gender_cat_kids(p['style'])
            if not (p['style'].upper().startswith('RB') or p['style'].upper().startswith('RG')):
                flags.append(('KIDS generic style->Boys',p['style'],p['desc']))
        else: gpref,cat=cfg['gender'],cfg['cat']
        nt=titlecase(p['desc'])
        p['name']="%s %s #%s"%(gpref,nt,p['style'])
        p['category']=cat
        if not p['p1']: flags.append(('missing price',p['style'],p['name']))
        if not p['colors']: flags.append(('no colors->simple',p['style'],p['name']))
        allprods.append(p)

print('PRODUCTS (L/M/K):',len(allprods),'| by cat:',dict(Counter(p['category'] for p in allprods)))
print('multi-run products:',sum(1 for p in allprods if len(p['runs'])>1))
print('dup SKUs:',[k for k,v in Counter(p['style'] for p in allprods).items() if v>1])


# ---------- PIJAMAS (3 sub-sections, suffix SKU by dept) ----------
PJ={'LADIES':('L',"Women's",'Women'),'MENS':('M',"Men's",'Men'),'KIDS':('K',"Kids'",'Boys')}
def parse_pijamas():
    ws=wb['PIJAMAS']; dept=None; layout='std'; laststyle=None; groups=OrderedDict()
    for r in range(1,ws.max_row+1):
        tag=(val(ws,r,2)+' '+val(ws,r,3)).upper()
        if 'PIJAMAS LADIES' in tag: dept,layout,laststyle='LADIES','std',None; continue
        if 'PIJAMAS MENS'   in tag: dept,layout,laststyle='MENS','std',None; continue
        if 'PIJAMAS KIDS'   in tag: dept,layout,laststyle='KIDS','kids',None; continue
        c2=val(ws,r,2)
        if not dept or is_header(c2) or c2.upper().startswith('STYLE'): continue
        style_raw=c2; color=val(ws,r,3); size=val(ws,r,4)
        if not (style_raw or color or size): continue
        style=re.split(r'[\s\n\t]+',style_raw)[0] if style_raw else (laststyle or '')
        if style: laststyle=style
        if layout=='std':
            ratio='-'.join(val(ws,r,c) for c in range(5,9) if val(ws,r,c))
            pcs=val(ws,r,10); price=val(ws,r,15)
        else:
            cells=[val(ws,r,c) for c in list(range(5,15))+[18,19]]
            ratio='-'.join(x for x in cells if x and x.replace('.','').isdigit())
            pcs=val(ws,r,20); price=val(ws,r,15)
        if style:
            key=(style,dept)
            if key not in groups:
                groups[key]=dict(sheet='PIJAMAS',style='%s-%s'%(style,PJ[dept][0]),desc='Pajama Set',
                                 colors=[],runs=[],p1=price,p5=val(ws,r,16),dept=dept)
            cur=groups[key]
            if not cur['p1'] and price: cur['p1']=price
        cur=groups.get((style,dept))
        if cur is None: continue
        if color:
            cc=color.split('-')[-1].strip() if color.upper().startswith(style.upper()) else clean_color(color)
            if cc: cur['colors'].append(cc)
        if size or ratio:
            lbl=run_label(size); 
            if not any((run_label(s2),r2)==(lbl,ratio) for s2,r2,_ in cur['runs']):
                cur['runs'].append((size.strip() or 'One Size', ratio, pcs))
    out=[]
    for p in groups.values():
        seen=set(); cc=[]
        for c in p['colors']:
            if c and c.lower() not in seen: seen.add(c.lower()); cc.append(c)
        p['colors']=cc
        gpref,cat=PJ[p['dept']][1],PJ[p['dept']][2]
        p['name']="%s Pajama Set #%s"%(gpref,p['style']); p['category']=cat
        out.append(p)
    return out

for p in parse_pijamas():
    if not p['p1']: flags.append(('missing price',p['style'],p['name']))
    if not p['colors']: flags.append(('no colors->simple',p['style'],p['name']))
    allprods.append(p)
print('with PIJAMAS total:',len(allprods),'| pijama:',sum(1 for p in allprods if p['sheet']=='PIJAMAS'))

# write CSV
COLS=["Type","SKU","Name","Published","Is featured?","Visibility in catalog","Short description",
"Description","In stock?","Regular price","Categories","Attribute 1 name","Attribute 1 value(s)",
"Attribute 1 visible","Attribute 1 global","Attribute 2 name","Attribute 2 value(s)","Attribute 2 visible",
"Attribute 2 global","Meta: _chase_size_runs","Parent"]
out=open(OUT_CSV,'w',newline='')
w=csv.DictWriter(out,fieldnames=COLS); w.writeheader(); rows=0
for p in allprods:
    sval=', '.join(run_label(s) for s,_,_ in p['runs']) or 'One Size'
    common=dict(Published=1,**{"Is featured?":0,"Visibility in catalog":"visible","Short description":short_desc(p),
        "Description":"","In stock?":1,"Categories":p['category'],
        "Attribute 2 name":"Size","Attribute 2 value(s)":sval,"Attribute 2 visible":1,"Attribute 2 global":1,
        "Meta: _chase_size_runs":size_runs_field(p)})
    if p['colors']:
        w.writerow({**common,"Type":"variable","SKU":p['style'],"Name":p['name'],"Regular price":"",
            "Attribute 1 name":"Color","Attribute 1 value(s)":", ".join(p['colors']),
            "Attribute 1 visible":1,"Attribute 1 global":1}); rows+=1
        for c in p['colors']:
            w.writerow({"Type":"variation","SKU":"%s-%s"%(p['style'],slug(c)),"Published":1,"In stock?":1,
                "Regular price":p['p1'],"Attribute 1 name":"Color","Attribute 1 value(s)":c,
                "Attribute 1 visible":1,"Attribute 1 global":1,"Parent":p['style']}); rows+=1
    else:
        w.writerow({**common,"Type":"simple","SKU":p['style'],"Name":p['name'],"Regular price":p['p1'],
            "Attribute 1 name":"Color","Attribute 1 value(s)":"","Attribute 1 visible":"","Attribute 1 global":""}); rows+=1
out.close()
print('CSV rows:',rows)
# report
rep=open(OUT_REP,'w')
rep.write("RND 2026 import (LADIES+MENS+KIDS+PIJAMAS) — %d products, %d rows.\nPajamas: SKUs suffixed -L/-M/-K by dept; print codes (LPJ08-A..) are placeholder color labels to rename later.\n\n"%(len(allprods),rows))
miss=sorted(set((f[1],f[2]) for f in flags if f[0]=='missing price'))
rep.write("== %d MISSING PRICE (blank in CSV; fill in WP) ==\n"%len(miss))
for s,n in miss: rep.write("  %-10s %s\n"%(s,n))
nocol=sorted(set((p['style'],p['name']) for p in allprods if not p['colors']))
rep.write("\n== %d NO-COLOR -> SIMPLE products ==\n"%len(nocol))
for s,n in nocol: rep.write("  %-10s %s\n"%(s,n))
gen=sorted(set((f[1],f[2]) for f in flags if f[0]=='KIDS generic style->Boys'))
rep.write("\n== %d KIDS generic style defaulted to Boys (verify) ==\n"%len(gen))
for s,n in gen: rep.write("  %-10s %s\n"%(s,n))
rep.close()
print('report written')
