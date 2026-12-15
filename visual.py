"""Place a source crop, editable evidence table or native category chart on a prepared slide."""
from pathlib import Path
from zipfile import ZipFile
import sys, json, math, hashlib, csv
from pptx import Presentation
from pptx.util import Inches,Pt
from pptx.enum.chart import XL_CHART_TYPE,XL_LEGEND_POSITION
from pptx.chart.data import CategoryChartData
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.enum.text import PP_ALIGN
from lxml import etree as E

def sha(p):return hashlib.sha256(p.read_bytes()).hexdigest()
def check(x,msg):
    if not x:raise ValueError(msg)

def apply(deck,plan,out):
    spec=json.loads(plan.read_text(encoding='utf-8-sig'))
    out.mkdir(parents=True,exist_ok=False)
    prs=Presentation(deck)
    log=[]
    for j,item in enumerate(spec,1):
        i=item['page']
        check(1<=i<=len(prs.slides),'page')
        slide=prs.slides[i-1]
        src=plan.parent/item['file']
        check(item['loc'].strip() and item['alt'].strip(),'source and description')
        x,y,w,h=[Inches(a) for a in item['box']]
        check(min(x,y)>=0 and min(w,h)>0 and x+w<=prs.slide_width+10 and y+h<=prs.slide_height+10,'outside')
        record=dict(item,source_sha256=sha(src))
        if 'crop_pt' in item:
            import fitz
            with fitz.open(src) as doc:
                pg=item['physical_page']
                check(1<=pg<=len(doc),'PDF page')
                page=doc[pg-1]
                box=fitz.Rect(item['crop_pt'])
                check(page.rotation==0 and not box.is_empty and page.rect.contains(box),'check rotation or crop')
                image=out/f'crop-{j}.png'
                pix=page.get_pixmap(matrix=fitz.Matrix(3,3),clip=box,alpha=False)
                pix.save(str(image))
                scale=min(w/pix.width,h/pix.height)
                a,b=round(pix.width*scale),round(pix.height*scale)
                shape=slide.shapes.add_picture(str(image),x+(w-a)//2,y+(h-b)//2,a,b)
                record.update(crop_hash=sha(image),pixel_size=[pix.width,pix.height])
        else:
            with src.open(encoding='utf-8-sig',newline='') as f:
                header,*rows=csv.reader(f)
            check(rows and len(header)>1 and all(len(r)==len(header) for r in rows),'rectangular data')
            if item['kind']=='table':
                shape=slide.shapes.add_table(len(rows)+1,len(header),x,y,w,h)
                for a,row in enumerate([header]+rows):
                    for b,val in enumerate(row):
                        cell=shape.table.cell(a,b)
                        cell.text=val
                        for para in cell.text_frame.paragraphs:
                            para.font.size=Pt(item.get('pt',18))
                            para.alignment=PP_ALIGN.RIGHT if b else PP_ALIGN.LEFT
                shape.table.first_row=True
                shape.table.horz_banding=True
            else:
                kind={'column':XL_CHART_TYPE.COLUMN_CLUSTERED,'bar':XL_CHART_TYPE.BAR_CLUSTERED,
                      'line':XL_CHART_TYPE.LINE_MARKERS}[item['kind']]
                data=CategoryChartData()
                labels=[r[0] for r in rows]
                check(all(labels) and len(set(labels))==len(labels),'ambiguous categories')
                data.categories=labels
                values=[]
                for k,name in enumerate(header[1:],1):
                    vals=[float(r[k]) for r in rows]
                    check(all(map(math.isfinite,vals)),'invalid chart data')
                    data.add_series(name,vals,number_format=item.get('format','General'))
                    values.append(vals)
                if 'replace_id' in item:
                    shape=next(s for s in slide.shapes if s.shape_id==item['replace_id'])
                    check(shape.has_chart and shape.chart.chart_type==kind and len(shape.chart.plots)==1,'chart kind')
                    shape.chart.replace_data(data)
                else:
                    shape=slide.shapes.add_chart(kind,x,y,w,h,data)
                    chart=shape.chart
                    chart.has_legend=len(values)>1
                    if chart.has_legend:
                        chart.legend.position=XL_LEGEND_POSITION.BOTTOM
                        chart.legend.include_in_layout=False
                    chart.value_axis.has_title=True
                    chart.value_axis.axis_title.text_frame.text=item['axis']
                    if kind!=XL_CHART_TYPE.LINE_MARKERS:
                        if min(map(min,values))>=0:chart.value_axis.minimum_scale=0
                        elif max(map(max,values))<=0:chart.value_axis.maximum_scale=0
                    chart.font.size=Pt(item.get('pt',16))
                record['values']=values
                record['categories']=labels
                record['series']=header[1:]
        meta=shape._element.xpath('./*/p:cNvPr')[0]
        meta.set('descr',item['alt']+' | '+item['loc'])
        record.update(shape_id=shape.shape_id,actual_box_emu=[shape.left,shape.top,shape.width,shape.height])
        log.append(record)
    target=out/'deck.pptx'
    prs.save(target)
    verify=Presentation(target)
    for item in log:
        s=next(s for s in verify.slides[item['page']-1].shapes if s.shape_id==item['shape_id'])
        if 'values' in item:
            check([srs.name for srs in s.chart.series]==item['series'],'series names')
            check([cat.label for cat in s.chart.plots[0].categories]==item['categories'],'categories')
            check([list(srs.values) for srs in s.chart.series]==item['values'],'cache mismatch')
            check(s.chart.part.chart_workbook.xlsx_part is not None,'missing embedded workbook')
        elif 'crop_hash' in item:
            check(hashlib.sha256(s.image.blob).hexdigest()==item['crop_hash'],'image drift')
        else:
            with (plan.parent/item['file']).open(encoding='utf-8-sig',newline='') as f:
                check([[c.text for c in row.cells] for row in s.table.rows]==list(csv.reader(f)),'table drift')
    (out/'visuals.json').write_text(json.dumps(dict(before=sha(deck),after=sha(target),items=log),ensure_ascii=False,indent=2),encoding='utf8')
    print('reopened and checked',len(log),'visuals')
if __name__=='__main__':apply(*map(Path,sys.argv[1:]))
