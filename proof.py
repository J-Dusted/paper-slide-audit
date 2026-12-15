"""Render the actual deck, compare template lineage, source evidence and edit scope."""
from pathlib import Path
import hashlib, json, sys, tempfile, shutil, subprocess, re, unicodedata
from zipfile import ZipFile
from xml.etree import ElementTree as ET
from difflib import unified_diff
import fitz
from slidecheck import parts, text, norm, sha, run as check

def signature(z, f):
    root=ET.fromstring(z.read(f))
    # Ignore namespace prefixes and rel numbers. Hash layout structure and actual theme.
    def node(e):
        return [e.tag,sorted((k,v) for k,v in e.attrib.items() if 'relationships}' not in k),
                (e.text or '').strip(),[node(x) for x in e]]
    return hashlib.sha256(json.dumps(node(root),ensure_ascii=False).encode()).hexdigest()

def lineage(z, layout):
    paths=[layout]
    for kind in ['slideMaster','theme']:
        paths.append(next(p for t,p in parts(z,paths[-1]).values() if t==kind))
    return [signature(z,f) for f in paths]

def inventory(deck):
    out=[]
    with ZipFile(deck) as z:
        pres='ppt/presentation.xml'
        root=ET.fromstring(z.read(pres))
        rel=parts(z,pres)
        size=root.find('./{*}sldSz')
        dims=[int(size.get(k)) for k in ('cx','cy')]
        for el in root.findall('./{*}sldIdLst/{*}sldId'):
            f=rel[next(v for k,v in el.attrib.items() if k.endswith('}id'))][1]
            s=ET.fromstring(z.read(f))
            links=parts(z,f)
            layout=next(p for t,p in links.values() if t=='slideLayout')
            notes=next((text(ET.fromstring(z.read(p))) for t,p in links.values() if t=='notesSlide'),'')
            def assets(f):
                return sorted([t,sha_bytes(z.read(p))] for t,p in parts(z,f).values()
                             if t in ('image','chart','package','oleObject','video','audio'))
            shapes={}
            for obj in s.find('./{*}cSld/{*}spTree'):
                name=obj.find('./*/{*}cNvPr')
                if name is None:continue
                ph=obj.find('./*/{*}nvPr/{*}ph')
                related=[links[v] for e in obj.iter() for k,v in e.attrib.items() if 'relationships}' in k and v in links]
                shapes[name.get('id')]=dict(name=name.get('name'),text=text(obj),
                    placeholder=ph.get('idx','0') if ph is not None else None,
                    xml=sha_bytes(ET.tostring(obj)),links=[[t,sha_bytes(z.read(p))] for t,p in related if t in ('image','chart','package')])
            out.append(dict(part=f,layout=layout,lineage=lineage(z,layout),objects=shapes,notes=notes,
                assets=assets(f)+[item for t,p in links.values() if t=='chart' for item in assets(p)],
                native_tables=len(s.findall('.//{*}tbl')),charts=sum(t=='chart' for t,p in links.values())))
    return dims,out
def sha_bytes(b):return hashlib.sha256(b).hexdigest()

def export(deck,d):
    exe=shutil.which('soffice') or shutil.which('libreoffice')
    if not exe:
        exe=Path('C:/Program Files/LibreOffice/program/soffice.com')
        if not exe.exists(): raise RuntimeError('No Office renderer. Supply a real PDF exported separately.')
    with tempfile.TemporaryDirectory() as tmp:
        p=subprocess.run([str(exe),'-env:UserInstallation='+Path(tmp).resolve().as_uri(),
             '--headless','--convert-to','pdf','--outdir',str(d),str(deck)],capture_output=True,timeout=150)
        (d/'office.log').write_bytes(p.stdout+p.stderr)
        p.check_returncode()
    pdf=d/(deck.stem+'.pdf')
    if not pdf.is_file():raise RuntimeError('No PDF, see office.log')
    return pdf

def save(f,item):
    f.write_text(json.dumps(item,ensure_ascii=False,indent=2),encoding='utf8')

def run(deck,review,d,pdf=None):
    d.mkdir(parents=True,exist_ok=False)
    opts=json.loads(review.read_text(encoding='utf-8-sig'))
    dims,slides=inventory(deck)
    save(d/'editable.json',slides)
    issues=[]
    base=review.parent
    old=[]
    if opts.get('starter'):old=inventory(base/opts['starter'])[1]
    chains={}
    if opts.get('template'):
        template=base/opts['template']
        with ZipFile(template) as z:
            chains={f:lineage(z,f) for f in z.namelist() if re.fullmatch(r'ppt/slideLayouts/slideLayout\d+\.xml',f)}
        if inventory(template)[0]!=dims:issues.append([0,'slide size differs from template'])
    pdf=pdf or export(deck,d)
    check(deck,pdf,review,d/'checks.json')
    issues.extend(json.loads((d/'checks.json').read_text(encoding='utf8'))['issues'])
    pages=[]
    sources={}
    with fitz.open(pdf) as doc:
        for i,(s,req) in enumerate(zip(slides,opts['pages']),1):
            row=dict(page=i,source=req['source'],claim=req.get('claim'),seconds=req['seconds'],
                     layout=s['layout'],notes=s['notes'],proof=[],changes=[])
            pages.append(row)
            def flag(m):issues.append([i,m])
            if chains:
                row['matching_templates']=[k for k,v in chains.items() if v==s['lineage']]
                if not row['matching_templates']:flag('layout/master/theme differ from target, inspect XML')
            for key in ('charts','native_tables'):
                if key in req and s[key]!=req[key]:flag(key+' count')
            if 'old' in req:
                if not 1<=req['old']<=len(old):flag('invalid old page')
                else:
                    a=old[req['old']-1]
                    row['from_page']=req['old']
                    for k in sorted(set(a['objects'])|set(s['objects'])):
                        left,right=a['objects'].get(k),s['objects'].get(k)
                        if left!=right:row['changes'].append(dict(id=k,before=left,after=right))
                    row['notes_diff']=list(unified_diff(a['notes'].splitlines(),s['notes'].splitlines(),lineterm=''))
                    row['other_changes']=[k for k in ('assets','lineage') if s[k]!=a[k]]
                    if req.get('locked') and any(row[k] for k in ('changes','notes_diff','other_changes')):
                        flag('protected page changed')
                    if 'allow_ids' in req and any(r['id'] not in req['allow_ids'] for r in row['changes']):
                        flag('object outside edit scope')
            for ref in req.get('quotes',[]):
                f=base/ref['file']
                if f not in sources:
                    if f.suffix.lower()=='.pdf':
                        with fitz.open(f) as src:sources[f]=[p.get_text() for p in src]
                    else:sources[f]=f.read_text(encoding='utf-8-sig').split('\f')
                n,q=ref['page'],ref['quote']
                hit=bool(norm(q)) and 1<=n<=len(sources[f]) and norm(q) in norm(sources[f][n-1])
                row['proof'].append(dict(ref,located=hit,sha256=sha(f)))
                if not hit:flag('source fragment unresolved '+q[:50])
            if i>len(doc):continue
            pg=doc[i-1]
            if abs(pg.rect.width/pg.rect.height-dims[0]/dims[1])>.005:flag('aspect ratio changed')
            pg.get_pixmap(matrix=fitz.Matrix(1.6,1.6),alpha=False).save(str(d/f'page-{i:03}.png'))
            row['images']=len(pg.get_image_info())
            if row['images']<req.get('min_images',0):flag('inspect missing image or vector conversion')
            visible=pg.get_text()
            if any(t in visible for t in ['\ufffd','\u25a1','\x00']):flag('possible font substitution')
            row['lines']=[]
            for b in pg.get_text('dict',flags=0)['blocks']:
                for line in b.get('lines',[]):
                    r=fitz.Rect(line['bbox'])
                    label=''.join(x['text'] for x in line['spans']).strip()
                    if not label or not abs(r):continue
                    for other in row['lines']:
                        t=fitz.Rect(other['box'])
                        if abs(t&r)>.32*min(abs(t),abs(r)):
                            flag('possible collision '+label[:28]+' / '+other['text'][:28])
                    row['lines'].append(dict(text=label,box=list(r)))
            for phrase in req.get('avoid',[]):
                if norm(phrase) in norm(visible) or norm(phrase) in norm(s['notes']):flag('obsolete text '+phrase)
    report=dict(deck=sha(deck),pdf=sha(pdf),pages=pages,issues=issues,
                seconds=sum(r['seconds'] for r in pages),unmapped_starter_pages=sorted(set(range(1,len(old)+1))-{r.get('from_page') for r in pages}))
    save(d/'reviewed.json',report)
    print('pages',len(pages),'review items',len(issues),'see reviewed.json')
    return int(bool(issues))
if __name__=='__main__':
    sys.exit(run(*map(Path,sys.argv[1:])))

