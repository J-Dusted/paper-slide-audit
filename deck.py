"""Plan-driven PowerPoint editing and evidence checks. Paths relative to cwd."""
import collections.abc
import sys, json, re, hashlib, shutil, subprocess, tempfile, unicodedata
from pathlib import Path
from datetime import datetime, timezone
import pptx
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import MSO_AUTO_SIZE

def read(f):
    return json.loads(Path(f).read_text(encoding="utf-8-sig"))

def write(f, obj):
    Path(f).write_text(json.dumps(obj, ensure_ascii=False, indent=2), encoding="utf8")

def digest(f):
    return hashlib.sha256(Path(f).read_bytes()).hexdigest()

def norm(s):
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", s)).replace("−","-")

def contains_value(value, text):
    token=norm(value)
    left=r"(?<![0-9.,+\-])" if token[:1].isdigit() else ""
    right=r"(?!\d|\.\d)" if token[-1:].isdigit() else ""
    return bool(token and re.search(left+re.escape(token)+right,norm(text)))

def pages(path):
    if Path(path).suffix.lower() != ".pdf":
        return Path(path).read_text(encoding="utf8").split("\f")
    try:
        import fitz
        with fitz.open(path) as doc:
            return [p.get_text() for p in doc]
    except (ImportError, AttributeError):
        data = subprocess.check_output(["pdftotext","-layout",str(path),"-"])
        return data.decode("utf8").rstrip("\f").split("\f")

def describe(slide):
    return [dict(id=s.shape_id, name=s.name,
                 idx=s.placeholder_format.idx if s.is_placeholder else None,
                 kind=str(s.placeholder_format.type if s.is_placeholder else s.shape_type),
                 xywh=[round((v or 0)/914400,3) for v in (s.left,s.top,s.width,s.height)],
                 text=getattr(s,"text","")[:120]) for s in slide.shapes]

def layouts(pr):
    return [l for m in pr.slide_masters for l in m.slide_layouts]

def inspect(f):
    pr=Presentation(f)
    print(json.dumps(dict(size=[pr.slide_width/914400,pr.slide_height/914400],
        layouts=[(i,l.name,describe(l)) for i,l in enumerate(layouts(pr))],
        slides=[(i,s.slide_layout.name,describe(s)) for i,s in enumerate(pr.slides,1)]),
        ensure_ascii=False,indent=1))

def put(shape, text, size=None):
    tf=shape.text_frame
    old=tf.paragraphs[0]
    # Keep paragraph and first run formatting, remove obsolete sample runs.
    for p in tf.paragraphs[1:]:
        tf._txBody.remove(p._p)
    run=old.runs[0] if old.runs else old.add_run()
    for el in list(old._p):
        if el.tag.split("}")[-1] in ("r","br","fld") and el is not run._r:
            old._p.remove(el)
    run.text=text.split("\n")[0]
    if size:
        run.font.size=Pt(size)
    for line in text.split("\n")[1:]:
        p=tf.add_paragraph()
        p.text=line
        if size:
            p.font.size=Pt(size)
    tf.auto_size=MSO_AUTO_SIZE.NONE
    tf.word_wrap=True

def build(plan, out):
    out=Path(out)
    out.mkdir(exist_ok=True,parents=True)
    base=plan["base"]
    pr=Presentation(base)
    original=list(pr.slides)
    ids=list(pr.slides._sldIdLst)
    used=set()
    order=[]
    sources={k:pages(v) for k,v in plan["sources"].items()}
    rows=[]
    warnings=[]
    before={}
    for i,row in enumerate(plan["slides"],1):
        def flag(msg):
            warnings.append([i,msg])
        if "reuse" in row:
            j=row["reuse"]-1
            assert 0<=j<len(original) and j not in used, "invalid or duplicate reuse"
            used.add(j)
            s=original[j]
            order.append(ids[j])
            before[i]=describe(s)
        else:
            s=pr.slides.add_slide(layouts(pr)[row["layout"]])
            order.append(pr.slides._sldIdLst[-1])
        shapes={str(x.shape_id):x for x in s.shapes}
        touched=[]
        for key,txt in row.get("fill",{}).items():
            sh=shapes[key[1:]] if key.startswith("#") else s.placeholders[int(key)]
            put(sh,txt,row.get("pt",{}).get(key))
            touched.append(sh)
        for obj in row.get("add",[]):
            x,y,w,h=map(Inches,obj["box"])
            if "file" in obj:
                pic=s.shapes.add_picture(obj["file"],x,y,width=w)
                if pic.height>h:
                    pic.width=int(pic.width*h/pic.height)
                    pic.height=h
                pic.left=x+(w-pic.width)//2
                pic.top=y+(h-pic.height)//2
                pic._element.nvPicPr.cNvPr.set("descr",obj["alt"])
                touched.append(pic)
            elif "cells" in obj:
                cells=obj["cells"]
                tab=s.shapes.add_table(len(cells),len(cells[0]),x,y,w,h)
                for a,line in enumerate(cells):
                    assert len(line)==len(cells[0])
                    for b,t in enumerate(line):
                        put(tab.table.cell(a,b),str(t),obj["pt"])
                touched.append(tab)
            else:
                sh=s.shapes.add_textbox(x,y,w,h)
                put(sh,obj["text"],obj["pt"])
                touched.append(sh)
        for a,sh in enumerate(touched):
            x,y,w,h=sh.left,sh.top,sh.width,sh.height
            if x<0 or y<0 or x+w>pr.slide_width+500 or y+h>pr.slide_height+500:
                flag("bounds "+sh.name)
            for t in touched[:a]:
                if min(x+w,t.left+t.width)-max(x,t.left)>18000 and min(y+h,t.top+t.height)-max(y,t.top)>18000:
                    flag("check overlap "+sh.name+" / "+t.name)
        refs=[]
        if not row["evidence"]:
            flag("missing evidence")
        for e in row["evidence"]:
            src=e["src"]
            n=e["page"]
            assert 1<=n<=len(sources[src]),(src,n)
            page=norm(sources[src][n-1])
            q=norm(e["quote"])
            if not q or q not in page:
                flag("check source visually: "+e["loc"])
            for value in e.get("values",[]):
                if not contains_value(value,q):
                    flag("value outside quote: "+value)
            refs.append(f'{src} p.{n} {e["loc"]}')
        if not row["notes"].strip() or norm(row["notes"])==norm(row["claim"]):
            flag("speaker notes")
        s.notes_slide.notes_text_frame.text=row["notes"]+"\n"+"\n".join(refs)
        rows.append(dict(row,slide=i,actual_layout=s.slide_layout.name))
    seq=pr.slides._sldIdLst
    for el in list(seq):
        seq.remove(el)
    for j,el in enumerate(ids):
        if j not in used:
            pr.part.drop_rel(el.rId)
    for el in order:
        seq.append(el)
    if plan.get("count",len(rows))!=len(rows):
        warnings.append([0,"count"])
    total=sum(r["seconds"] for r in rows)
    if total>plan["budget"]:
        warnings.append([0,"overtime"])
    dest=out/"talk.pptx"
    assert dest.resolve()!=Path(base).resolve()
    pr.save(dest)
    check=Presentation(dest)
    assert len(check.slides)==len(rows)
    for i,(r,s) in enumerate(zip(rows,check.slides),1):
        assert r["notes"] in s.notes_slide.notes_text_frame.text
        visible="\n".join(getattr(t,"text","") if not t.has_table else
            "\n".join(c.text for c in t.table.iter_cells()) for t in s.shapes)
        if norm(r["claim"]) not in norm(visible):
            warnings.append([i,"claim not literal in slide text"])
        for e in r["evidence"]:
            for v in e.get("values",[]):
                if not any(contains_value(v,line) for line in visible.splitlines()):
                    warnings.append([i,"value absent in editable text: "+v])
        r["visible"]=visible
    write(out/"evidence.json",rows)
    audit=dict(case_id=plan["case_id"],seconds=total,checks=warnings,
        input_sha256={f:digest(f) for f in [base,*plan["sources"].values()]},
        output_sha256=digest(dest),dropped=[j+1 for j in range(len(ids)) if j not in used],
        before=before,python=sys.version,pptx=pptx.__version__,
        utc=datetime.now(timezone.utc).isoformat(),render="pending")
    write(out/"audit.json",audit)
    print(len(rows),total,warnings)

def render(out):
    out=Path(out).resolve()
    audit=read(out/"audit.json")
    deck=out/"talk.pptx"
    assert digest(deck)==audit["output_sha256"]
    exe=shutil.which("libreoffice") or shutil.which("soffice")
    if not exe:
        raise RuntimeError("No LibreOffice. Render independently and document.")
    with tempfile.TemporaryDirectory() as d:
        subprocess.run([exe,"-env:UserInstallation="+Path(d).resolve().as_uri(),
            "--headless","--convert-to","pdf","--outdir",d,str(deck)],check=True,timeout=100)
        pdf=Path(d)/"talk.pdf"
        pp=pages(pdf)
        rows=read(out/"evidence.json")
        assert len(pp)==len(rows),"render page count"
        missing=[]
        for r,p in zip(rows,pp):
            for line in r["visible"].splitlines():
                if norm(line) and norm(line) not in norm(p):
                    missing.append([r["slide"],line])
        shutil.copyfile(pdf,out/"talk.pdf")
        audit["render"]=dict(engine=subprocess.check_output([exe,"--version"]).decode().strip(),
            pdf_sha256=digest(pdf),pages=len(pp),check_missing_text=missing)
        write(out/"audit.json",audit)
        print(audit["render"])

if __name__=="__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    op,f,*args=sys.argv[1:]
    if op=="inspect": inspect(f)
    elif op=="extract": write(args[0],dict(enumerate(pages(f),1)))
    elif op=="build": build(read(f),args[0])
    elif op=="render": render(f)
    else: raise ValueError(op)
