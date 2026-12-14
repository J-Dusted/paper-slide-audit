"""Usage: python slidecheck.py talk.pptx talk.pdf review.json findings.json
Requires PyMuPDF. review.json is an independent, source-derived checklist.
"""
from pathlib import Path
from xml.etree import ElementTree as E
from zipfile import ZipFile
import sys, re, json, posixpath, hashlib, unicodedata
def norm(s):
    return re.sub(r'\s+','',unicodedata.normalize('NFKC',s)).replace('−','-')
def sha(p):
    return hashlib.sha256(Path(p).read_bytes()).hexdigest()
def parts(z,p):
    f=posixpath.join(posixpath.dirname(p),'_rels',posixpath.basename(p)+'.rels')
    if f not in z.namelist():return {}
    return {a.get('Id'):(a.get('Type').split('/')[-1],
        posixpath.normpath(posixpath.join(posixpath.dirname(p),a.get('Target'))).lstrip('/'))
        for a in E.fromstring(z.read(f)) if a.get('TargetMode')!='External'}
def text(r):
    return '\n'.join(''.join(t.text or '' for t in p.findall('.//{*}t')) for p in r.findall('.//{*}p'))
def markers(s):
    return re.findall(r'(?<![A-Za-z0-9.])[+\-−]?\d+(?:\.\d+)?(?:[eE][+\-]?\d+)?(?:\s*[%‰])?',unicodedata.normalize('NFKC',s))
def match(a,s):
    return re.search((r'(?<![\d.+-])' if a[:1].isdigit() else '')+re.escape(norm(a))+(r'(?!\d|\.\d)' if a[-1:].isdigit() else ''),norm(s))
def run(deck,pdf,review,dest):
    import fitz
    spec=json.loads(Path(review).read_text(encoding='utf-8-sig'))
    expected=spec['pages']
    issues=[]
    rows=[]
    def flag(i,s):
        issues.append([i,s])
    with ZipFile(deck) as z, fitz.open(pdf) as doc:
        p='ppt/presentation.xml'
        rel=parts(z,p)
        root=E.fromstring(z.read(p))
        ids=root.findall('./{*}sldIdLst/{*}sldId')
        if len(ids)!=len(doc) or len(ids)!=len(expected):flag(0,'page count')
        if sum(x['seconds'] for x in expected)>spec['budget']:flag(0,'over budget')
        for i,node in enumerate(ids,1):
            e=expected[i-1] if i<=len(expected) else {}
            f=rel[next(v for k,v in node.attrib.items() if k.endswith('}id'))][1]
            s=E.fromstring(z.read(f))
            if s.get('show') in ('0','false'):flag(i,'hidden')
            links=parts(z,f)
            for kind,path in links.values():
                if path not in z.namelist():flag(i,'broken '+path)
            notes=next((text(E.fromstring(z.read(b))) for a,b in links.values() if a=='notesSlide' and b in z.namelist()),'')
            if not re.search(r'[^\s\d]',notes):flag(i,'missing notes')
            layout=next((b for a,b in links.values() if a=='slideLayout'),None)
            if not layout or e.get('layout',layout)!=layout:flag(i,'layout mismatch')
            chain=[layout]
            for typ in ['slideMaster','theme']:
                links2=parts(z,chain[-1]) if chain[-1] else {}
                chain.append(next((b for a,b in links2.values() if a==typ),None))
            if not all(k and k in z.namelist() for k in chain):flag(i,'incomplete template chain')
            visible=text(s)
            if not visible.strip():flag(i,'no editable text')
            if not e.get('source'):flag(i,'source not specified')
            if not e.get('anchors'):flag(i,'no expected text')
            if e.get('seconds',0)<=0:flag(i,'missing duration')
            pg=doc[i-1] if i<=len(doc) else None
            shown=pg.get_text() if pg else ''
            for v in e.get('anchors',[]):
                if not match(v,visible):flag(i,'editable text missing '+v)
                if not match(v,shown):flag(i,'PDF missing '+v)
            for t in e.get('cues',[]):
                if norm(t) not in norm(notes):flag(i,'missing cue '+t)
            for a in e.get('bindings',[]):
                # Require the label and its value in the same native row or paragraph.
                chunks=[text(r) for r in s.findall('.//{*}tr')]+visible.splitlines()
                if not any(all(match(v,c) for v in a) for c in chunks):
                    flag(i,'verify label/value '+str(a))
            allowed={norm(x) for x in e.get('numbers',[])}
            seen={norm(x) for x in markers(visible)}
            printed={norm(x) for x in markers(shown)}
            for x in sorted(seen-allowed):flag(i,'unmapped number '+x)
            for x in sorted(seen-printed):flag(i,'number absent in PDF '+x)
            for x in sorted(allowed-seen):flag(i,'expected number absent '+x)
            for x in sorted(printed-seen):flag(i,'PDF-only number or footer '+x)
            fonts=set()
            if pg:
                for b in pg.get_text('dict',flags=0)['blocks']:
                    for line in b.get('lines',[]):
                        for span in line['spans']:
                            fonts.add(span['font'])
                            x,y,r,t=span['bbox']
                            if min(x,y)<-1 or r>pg.rect.width+1 or t>pg.rect.height+1:flag(i,'edge '+span['text'])
                            if span['size']<spec.get('min_pt',0)-.1:flag(i,'small text '+span['text'])
            rows.append(dict(page=i,source=e.get('source'),chain=chain,fonts=sorted(fonts),
                editable_text=visible,notes=notes,rendered=shown,numbers=sorted(seen)))
    Path(dest).write_text(json.dumps(dict(deck=sha(deck),pdf=sha(pdf),review=sha(review),pages=rows,
        issues=issues),ensure_ascii=False,indent=2),encoding='utf8')
    print(len(rows),'pages;',len(issues),'items for review')
    return int(bool(issues))
if __name__=='__main__':sys.exit(run(*sys.argv[1:]))
