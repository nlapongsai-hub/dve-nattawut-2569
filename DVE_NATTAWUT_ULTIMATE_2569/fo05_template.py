"""FO05 document generator. Uses original user-supplied Word structure rather than a new table."""
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from docx.table import _Row
from copy import deepcopy
import datetime, re, json, base64, io

def keep_form_part(d, code):
    if code == '31401-2014':
        # The supplied stand-alone 4-page FO05 is the precise reference for this subject.
        return d
    body=d.element.body
    blocks=list(body.iterchildren())
    def txt(el):
        return Paragraph(el,d).text if el.tag.endswith('}p') else ''
    starts=[i for i,el in enumerate(blocks) if 'แบบนิเทศ วิเคราะห์งานและประสบการณ์' in txt(el)]
    if not starts: raise ValueError('ไม่พบแบบนิเทศในแม่แบบของรายวิชา '+code)
    begin=starts[0]
    next_section=next((i for i in range(begin+1,len(blocks)) if 'แบบสรุปประเมินผลการเรียนรู้' in txt(blocks[i])),None)
    if next_section is None:raise ValueError('ไม่พบจุดจบของแบบนิเทศ')
    for i,el in enumerate(blocks):
        if (i<begin or i>=next_section) and not el.tag.endswith('}sectPr'):
            body.remove(el)
    return d

def set_para(p, text):
    # Keep paragraph properties and styling (alignment, space before/after, tabs).
    if p.runs:
        p.runs[0].text=str(text)
        for r in p.runs[1:]:r.text=''
    else:p.add_run(str(text))
    for r in p.runs:
        r.font.color.rgb=RGBColor(0,0,0)

def fill_signing_line(p,a):
    # The form has two signature lines in one original paragraph.
    # Insert small horizontal signature images exactly inside that paragraph.
    p.clear()
    p.paragraph_format.keep_together=True
    p.add_run('ลงลายมือชื่อครูฝึก ')
    for side in ('trainer_sig',):
        v=a.get(side) or ''
        if v.startswith('data:image/png;base64,'):
            try:
                img=io.BytesIO(base64.b64decode(v.split(',',1)[1]))
                p.add_run().add_picture(img,width=Cm(2.5),height=Cm(0.85))
            except Exception:p.add_run('........................')
        else:p.add_run('........................')
    p.add_run('    ลงลายมือชื่อครูนิเทศ ')
    v=a.get('supervisor_sig') or ''
    if v.startswith('data:image/png;base64,'):
        try:
            img=io.BytesIO(base64.b64decode(v.split(',',1)[1]))
            p.add_run().add_picture(img,width=Cm(2.5),height=Cm(0.85))
        except Exception:p.add_run('........................')
    else:p.add_run('........................')
    for r in p.runs:r.font.color.rgb=RGBColor(0,0,0)

def paragraph_replace(d,a):
    sid=str(a['student_id']); student=a['student']; nr=sid[-2:]
    name=student['name'];date=a.get('visit_date') or ''
    try:
        dt=datetime.date.fromisoformat(date)
        thai_month=['มกราคม','กุมภาพันธ์','มีนาคม','เมษายน','พฤษภาคม','มิถุนายน','กรกฎาคม','สิงหาคม','กันยายน','ตุลาคม','พฤศจิกายน','ธันวาคม'][dt.month-1]
        date=f'{dt.day} {thai_month} {dt.year+543}'
    except:pass
    who=f'ชื่อ {name} ชั้น ปวส.2 เลขที่ {nr} ปีการศึกษา 2569'
    when=f"สัปดาห์ที่ {a.get('week') or '-'} วันที่ {date} เวลา {a.get('start_time') or '-'} ถึง {a.get('end_time') or '-'}"
    for p in d.paragraphs:
        t=p.text.strip()
        if (t.startswith('ชื่อ ') or t.startswith('ชื่อ.')) and ('ปีการศึกษา' in t or 'ชั้น' in t):set_para(p,who)
        elif t.startswith('สัปดาห์ที่'):set_para(p,when)
        elif t.startswith('อุปสรรคและปัญหา'):
            set_para(p,'อุปสรรคและปัญหา (ขาดความรู้และประสบการณ์ด้านใด)\n'+(a.get('problems') or ''))
        elif t.startswith('ข้อเสนอแนะ'):
            set_para(p,'ข้อเสนอแนะ (ควรเสริมความรู้และประสบการณ์ด้านใด)\n'+(a.get('advice') or ''))
        elif t in ('[ ]','[]'):
            set_para(p,'')
        elif 'ลงชื่อครูฝึก' in t or 'ลงลายมือชื่อครูฝึก' in t:
            # Signature images are placed directly on the original signing line.
            # No extra paragraphs or signature-only pages.
            fill_signing_line(p,a)
        elif 'ชื่อครูฝึก' in t and not 'สถานประกอบการ' in t:
            set_para(p,f"({a.get('trainer') or ''})                                         ({a.get('supervisor') or ''})")

def fill_fo05(d,a,duties):
    tables=[t for t in d.tables if len(t.columns)==12 and len(t.rows)>=4]
    if len(tables)!=2:raise ValueError('แม่แบบมีตารางประเมินไม่ครบสองชุด')
    # Each original table has a shared body row containing two main tasks; split
    # it into two body rows in the FIRST table, one row in the SECOND table.
    assigned=[['A1','A2'],['A3']]
    for tab_i,(table,mains) in enumerate(zip(tables,assigned)):
        # Keep one row per actual assessed main duty. Avoid inserting empty
        # placeholder duty rows which can force the table onto another page.
        active=[code for code in mains if any(x['main_code']==code for x in a['tasks'])]
        if not active:active=[mains[0]]
        if len(active)>1:
            base=deepcopy(table.rows[3]._tr)
            table._tbl.append(base)
        mains=active
        for row_i,code in enumerate(mains,3):
            cells=table.rows[row_i].cells
            entries=[x for x in a['tasks'] if x['main_code']==code]
            desc='\n'.join(f'{j+1}. {x["description"]}' for j,x in enumerate(entries))
            codes=list(dict.fromkeys(y for x in entries for y in json.loads(x['sub_codes'])))
            main=duties[a['course']].get(code,{'name':code})
            cells[0].text=desc
            cells[1].text=code+' '+main['name']+'\nงานย่อย '+(', '.join(codes) if codes else '—')
            grade=a['grades'].get(code,{})
            for base,key in [(2,'trainer_score'),(7,'supervisor_score')]:
                sc=grade.get(key)
                for n in range(1,6):
                    cells[base+n-1].text='✓' if sc==n else ''
            # Stop an individual task row from breaking across two pages.
            trPr=table.rows[row_i]._tr.get_or_add_trPr()
            if trPr.find(qn('w:cantSplit')) is None:trPr.append(OxmlElement('w:cantSplit'))
            for cell in cells:
                cell.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.TOP
                for p in cell.paragraphs:
                    for run in p.runs:
                        run.font.color.rgb=RGBColor(0,0,0)
                        if cell not in (cells[0],cells[1]):run.font.size=Pt(12)
        # remove original extra rows if any (none in supplied templates)
    return d

def generate(a,duties,source_docs):
    code=a['course']
    if code=='31401-2014':d=Document(source_docs/'fo05_2014_original.docx')
    else:d=keep_form_part(Document(source_docs/f'course_{code[-4:]}.docx'),code)
    paragraph_replace(d,a)
    fill_fo05(d,a,duties)
    # Remove red editing placeholders throughout the source document.
    for p in d.paragraphs:
        for r in p.runs:
            if '[' in r.text or ']' in r.text: r.text=r.text.replace('[','').replace(']','')
            r.font.color.rgb=RGBColor(0,0,0)
    return d

# Revision: individual task ratings, clean prose fields, two balanced pen signatures.
from docx.enum.text import WD_TAB_ALIGNMENT
from PIL import Image as PILImage

def _ink_image(value):
    if not value or not value.startswith('data:image/png;base64,'):return None
    try:
        raw=base64.b64decode(value.split(',',1)[1]); im=PILImage.open(io.BytesIO(raw)).convert('RGBA')
        alpha=im.getchannel('A'); pix=im.load()
        # Canvas strokes are opaque black in a transparent canvas. Preserve opacity
        # and convert each visible stroke to dark fountain-pen blue.
        for y in range(im.height):
            for x in range(im.width):
                r,g,b,a=pix[x,y]
                opacity=round(a*(255-min(r,g,b))/255)
                pix[x,y]=(12,39,119,opacity)
        box=im.getchannel('A').getbbox()
        if not box:return None
        im=im.crop(box); w,h=850,255
        im.thumbnail((w-24,h-12),PILImage.Resampling.LANCZOS)
        target=PILImage.new('RGBA',(w,h),(255,255,255,0))
        target.alpha_composite(im,((w-im.width)//2,(h-im.height)//2))
        buff=io.BytesIO();target.save(buff,format='PNG');buff.seek(0);return buff
    except Exception:return None

def _sign_line(p,a, names=False):
    set_para(p,'')
    p.clear()
    p.paragraph_format.keep_together=True
    p.paragraph_format.space_before=Pt(1)
    p.paragraph_format.space_after=Pt(1)
    p.paragraph_format.tab_stops.add_tab_stop(Cm(8.1),WD_TAB_ALIGNMENT.LEFT)
    if names:
        p.add_run('('+str(a.get('trainer') or ' ')+')')
        p.add_run('\t('+str(a.get('supervisor') or ' ')+')')
    else:
        p.add_run('ลงลายมือชื่อครูฝึก ')
        ink=_ink_image(a.get('trainer_sig'))
        if ink:p.add_run().add_picture(ink,width=Cm(3.6),height=Cm(1.08))
        p.add_run('\tลงลายมือชื่อครูนิเทศ ')
        ink=_ink_image(a.get('supervisor_sig'))
        if ink:p.add_run().add_picture(ink,width=Cm(3.6),height=Cm(1.08))
    for r in p.runs:r.font.color.rgb=RGBColor(0,0,0);r.font.size=Pt(14)

def _clean_body(d,a):
    sid=str(a['student_id']);name=a['student']['name']
    rawdate=a.get('visit_date') or ''
    try:
        dt=datetime.date.fromisoformat(rawdate)
        months=['มกราคม','กุมภาพันธ์','มีนาคม','เมษายน','พฤษภาคม','มิถุนายน','กรกฎาคม','สิงหาคม','กันยายน','ตุลาคม','พฤศจิกายน','ธันวาคม']
        rawdate=f'{dt.day} {months[dt.month-1]} {dt.year+543}'
    except Exception:pass
    for p in d.paragraphs:
        val=p.text.strip()
        if (val.startswith('ชื่อ ') or val.startswith('ชื่อ.')) and ('ปีการศึกษา' in val or 'ชั้น' in val):
            set_para(p,f'ชื่อ {name} ชั้น ปวส.2 เลขที่ {sid[-2:]} ปีการศึกษา 2569')
        elif val.startswith('สัปดาห์ที่'):
            set_para(p,f"สัปดาห์ที่ {a.get('week') or '-'} วันที่ {rawdate} เวลา {a.get('start_time') or '-'} ถึง {a.get('end_time') or '-'}")
        elif val.startswith('อุปสรรคและปัญหา'):
            set_para(p,'อุปสรรคและปัญหา (ขาดความรู้และประสบการณ์ด้านใด)\n'+str(a.get('problems') or '').strip())
        elif 'ข้อเสนอแนะ' in val:
            set_para(p,'ข้อเสนอแนะ (ควรเสริมความรู้และประสบการณ์ด้านใด)\n'+str(a.get('advice') or '').strip())
        elif val.startswith('ลงลายมือชื่อครูฝึก') or val.startswith('ลงชื่อครูฝึก'):
            _sign_line(p,a)
        elif val.startswith('ชื่อครูฝึก') or (val.startswith('(') and '.......' in val):
            _sign_line(p,a,names=True)
        elif val in ('[]','[ ]') or (val and re.fullmatch(r'[.\s…]+',val)):
            set_para(p,'')
        for r in p.runs:r.font.color.rgb=RGBColor(0,0,0)

def _ensure_sign_names(d,a):
    # Some embedded templates have only the signature line, without name slots.
    for p in list(d.paragraphs):
        if not p.text.startswith('ลงลายมือชื่อครูฝึก'):
            continue
        next_p=p._p.getnext()
        if next_p is not None and next_p.tag==qn('w:p'):
            next_text=Paragraph(next_p,p._parent).text
            if str(a.get('trainer') or '') in next_text and str(a.get('supervisor') or '') in next_text:
                continue
        el=OxmlElement('w:p');p._p.addnext(el)
        para=Paragraph(el,p._parent)
        _sign_line(para,a,names=True)

def _populate_table(table,records,a,duties,start):
    # Preserve the original 12-column header and append one body row per real task.
    if not records:
        for c in table.rows[3].cells:c.text=''
        pr=table.rows[3]._tr.get_or_add_trPr()
        for node in pr.findall(qn('w:trHeight')):pr.remove(node)
        return
    while len(table.rows)<3+len(records):
        table._tbl.append(deepcopy(table.rows[3]._tr))
    # Equal-height independent item rows; never merge evaluation scores.
    for j,task in enumerate(records):
        row=table.rows[3+j]
        cells=row.cells
        desc=re.sub(r'^\s*\d+(?:\.\d+)*[.)]?\s+', '', task['description'].strip())
        cells[0].text=f'{start+j}. {desc}'
        code=task['main_code']; sub=task.get('sub_codes',[])
        if isinstance(sub,str):
            try:sub=json.loads(sub)
            except:sub=[]
        cells[1].text=f"{code} {duties[a['course']][code]['name']}\nงานย่อย "+', '.join(sub)
        for side,off in [('trainer_score',2),('supervisor_score',7)]:
            rating=task.get(side)
            # Compatibility with historical entries: old main-level scores are
            # retained, but applied only when a task has no individual score.
            if rating is None:
                rating=a.get('grades',{}).get(code,{}).get(side)
            try:rating=int(rating)
            except (ValueError,TypeError):rating=None
            for n in range(1,6):cells[off+n-1].text='✓' if rating==n else ''
        pr=row._tr.get_or_add_trPr()
        for height_node in pr.findall(qn('w:trHeight')):pr.remove(height_node)
        if pr.find(qn('w:cantSplit')) is None:pr.append(OxmlElement('w:cantSplit'))
        for c in cells:
            c.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER
            for p in c.paragraphs:
                p.paragraph_format.space_before=Pt(0);p.paragraph_format.space_after=Pt(0)
                for r in p.runs:r.font.color.rgb=RGBColor(0,0,0)
    # clear any remainder cloned from original pre-populated template
    for row in table.rows[3+len(records):]:
        for c in row.cells:c.text=''

def generate(a,duties,source_docs):
    code=a['course']
    d=Document(source_docs/'fo05_2014_original.docx') if code=='31401-2014' else keep_form_part(Document(source_docs/f'course_{code[-4:]}.docx'),code)
    _clean_body(d,a)
    _ensure_sign_names(d,a)
    tables=[t for t in d.tables if len(t.columns)==12 and len(t.rows)>=4]
    if len(tables)!=2:raise ValueError('ไม่พบตาราง ฝอ-จบ-05 ทั้งสองช่วง')
    tasks=a['tasks']
    split=(len(tasks)+1)//2
    _populate_table(tables[0],tasks[:split],a,duties,1)
    _populate_table(tables[1],tasks[split:],a,duties,split+1)
    # Remove empty paragraph-carried section breaks that otherwise open an
    # empty third page after the last form. Retain the body-level sectPr.
    for el in list(d.element.body.iterchildren()):
        if el.tag==qn('w:p') and el.xpath('./w:pPr/w:sectPr'):
            if not Paragraph(el,d).text.strip():d.element.body.remove(el)
    # The supplied form contains fixed page-section breaks and trailing empty
    # paragraphs; strip *trailing* blanks that otherwise create an empty page.
    body=d.element.body
    for el in reversed(list(body.iterchildren())):
        if el.tag==qn('w:sectPr'):
            continue
        if el.tag!=qn('w:p'):
            break
        para=Paragraph(el,d)
        if para.text.strip() or el.xpath('.//w:drawing'):
            break
        body.remove(el)
    # Remove red example markers still sitting inside drawing/text-box runs.
    for node in d.element.body.xpath('.//w:t'):
        if node.text and node.text.strip() in ('[ ]','[]'):
            node.text=''
    return d

def _balanced_signature_blocks(d,a):
    # Dedicated two-column, borderless layout replaces inherited floating
    # signature tabs; prevents two halves drifting on different lines.
    for p in list(d.paragraphs):
        if not p.text.startswith('ลงลายมือชื่อครูฝึก'):
            continue
        anchor=p._p
        tbl=d.add_table(rows=1,cols=2)
        tbl.autofit=False
        for cell,side,label in zip(tbl.rows[0].cells,('trainer','supervisor'),('ครูฝึก','ครูนิเทศ')):
            cell.width=Cm(7.6)
            cell.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER
            head=cell.paragraphs[0]
            head.alignment=WD_ALIGN_PARAGRAPH.CENTER
            head.add_run('ลงลายมือชื่อ'+label)
            sigp=cell.add_paragraph()
            sigp.alignment=WD_ALIGN_PARAGRAPH.CENTER
            ink=_ink_image(a.get(side+'_sig'))
            if ink:sigp.add_run().add_picture(ink,width=Cm(4.1),height=Cm(1.30))
            else:sigp.add_run(' ')
            namep=cell.add_paragraph()
            namep.alignment=WD_ALIGN_PARAGRAPH.CENTER
            namep.add_run('('+str(a.get(side) or ' ')+')')
            for para in cell.paragraphs:
                para.paragraph_format.space_before=Pt(0)
                para.paragraph_format.space_after=Pt(0)
                for run in para.runs:
                    run.font.color.rgb=RGBColor(0,0,0)
                    run.font.size=Pt(14)
        # d.add_table inserts near the end by default. Move to the exact
        # location of the form's original signing paragraph.
        anchor.addprevious(tbl._tbl)
        next_el=anchor.getnext()
        parent=anchor.getparent();parent.remove(anchor)
        # Remove old parenthesized names paragraph, now replaced by table cells.
        if next_el is not None and next_el.tag==qn('w:p'):
            next_text=Paragraph(next_el,d).text
            if str(a.get('trainer') or '') in next_text or next_text.strip().startswith('('):
                next_el.getparent().remove(next_el)

_original_generate=generate
def generate(a,duties,source_docs):
    d=_original_generate(a,duties,source_docs)
    _balanced_signature_blocks(d,a)
    # The original template has floating textboxes for the old signing labels.
    # Remove those obsolete shapes, otherwise they cover the new right-hand label.
    for tx in list(d.element.body.xpath('.//w:txbxContent')):
        text=''.join(n.text or '' for n in tx.iter() if n.tag==qn('w:t'))
        if not ('ครูฝึก' in text or 'ครูนิเทศ' in text):continue
        node=tx
        while node is not None and node.tag.rsplit('}',1)[-1] not in ('drawing','pict'):
            node=node.getparent()
        if node is not None and node.getparent() is not None:
            node.getparent().remove(node)
    # Preserve blank paragraphs from the official original for form fidelity.
    return d


# Final-layout override: a single continuous assessment table, constrained to A4.
def generate(a,duties,source_docs):
    from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ROW_HEIGHT_RULE
    from docx.enum.text import WD_BREAK
    code=a['course']
    doc=Document(source_docs/'fo05_2014_original.docx') if code=='31401-2014' else keep_form_part(Document(source_docs/f'course_{code[-4:]}.docx'),code)
    body=doc.element.body
    # Drop the second duplicated assessment form in the original source. A single
    # Word table can flow onto the next page naturally, repeating its heading.
    seen=0;cut=None
    for el in list(body.iterchildren()):
        if el.tag==qn('w:p'):
            txt=Paragraph(el,doc).text
            if 'แบบนิเทศ วิเคราะห์งานและประสบการณ์' in txt:
                seen+=1
                if seen==2:cut=el;break
    if cut is not None:
        elems=list(body.iterchildren()); index=elems.index(cut)
        for el in elems[index:]:
            if el.tag!=qn('w:sectPr'):body.remove(el)
    # Keep only the first original form, ending at its first signature block.
    # Other course files contain a second pre-filled form without a repeated
    # "แบบนิเทศ" heading; removing it by heading alone is insufficient.
    blocks=list(body.iterchildren())
    sign_idx=next((i for i,e in enumerate(blocks) if e.tag==qn('w:p') and
                   ('ลงลายมือชื่อครูฝึก' in Paragraph(e,doc).text or
                    'ลงชื่อครูฝึก' in Paragraph(e,doc).text)), None)
    if sign_idx is not None:
        last=sign_idx
        if sign_idx+1<len(blocks) and blocks[sign_idx+1].tag==qn('w:p'):
            maybe=Paragraph(blocks[sign_idx+1],doc).text
            if 'ชื่อครูฝึก' in maybe or maybe.strip().startswith('('):last+=1
        for e in blocks[last+1:]:
            if e.tag!=qn('w:sectPr'):body.remove(e)
    tabs=[x for x in doc.tables if len(x.columns)==12]
    if not tabs:raise ValueError('ไม่พบตาราง ฝอ-จบ-05 จากต้นฉบับ')
    table=tabs[0]
    # Keep the same 12 columns and header captions; scale widths to fit within
    # the available A4 writing area. This avoids columns spilling past the edge.
    sec=doc.sections[0];sec.left_margin=Cm(2.15);sec.right_margin=Cm(2.15)
    table.autofit=False;table.alignment=WD_TABLE_ALIGNMENT.CENTER
    widths=[Cm(5.8),Cm(5.7)]+[Cm(0.49)]*10
    for grid_col,width in zip(table._tbl.tblGrid.gridCol_lst,widths):grid_col.w=width
    for row in table.rows:
        for i,c in enumerate(row.cells):
            c.width=widths[i]
    # One task = one real row and independent trainer/supervisor marks.
    records=a.get('tasks',[])
    if not records:records=[]
    while len(table.rows)<3+max(1,len(records)):
        table._tbl.append(deepcopy(table.rows[3]._tr))
    for j,row in enumerate(table.rows[3:]):
        if j>=len(records):
            for c in row.cells:c.text=''
            continue
        task=records[j];cells=row.cells
        desc=re.sub(r'^\s*\d+(?:\.\d+)*[.)]?\s+', '', str(task.get('description') or '').strip())
        cells[0].text=f'{j+1}. {desc}'
        main=task['main_code'];subs=task.get('sub_codes',[])
        if isinstance(subs,str):
            try:subs=json.loads(subs)
            except Exception:subs=[]
        cells[1].text=f'{main} {duties[code][main]["name"]}\nงานย่อย '+', '.join(subs)
        for field,start in [('trainer_score',2),('supervisor_score',7)]:
            rating=task.get(field)
            if rating is None:rating=a.get('grades',{}).get(main,{}).get(field)
            try:rating=int(rating)
            except (TypeError,ValueError):rating=None
            for n in range(1,6):cells[start+n-1].text='✓' if rating==n else ''
        trpr=row._tr.get_or_add_trPr()
        for oldheight in trpr.findall(qn('w:trHeight')):trpr.remove(oldheight)
        if trpr.find(qn('w:cantSplit')) is None:trpr.append(OxmlElement('w:cantSplit'))
        row.height_rule=WD_ROW_HEIGHT_RULE.AT_LEAST
        for i,c in enumerate(cells):
            c.width=widths[i]
            c.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER
            for para in c.paragraphs:
                para.paragraph_format.space_before=Pt(0);para.paragraph_format.space_after=Pt(0)
                if i>=2:para.alignment=WD_ALIGN_PARAGRAPH.CENTER
                for run in para.runs:
                    run.font.color.rgb=RGBColor(0,0,0)
                    run.font.size=Pt(10 if i>=2 else 11)
    # Mark table header rows to repeat only at natural page transitions.
    for row in table.rows[:3]:
        pr=row._tr.get_or_add_trPr()
        if pr.find(qn('w:tblHeader')) is None:pr.append(OxmlElement('w:tblHeader'))
    _clean_body(doc,a)
    # Clear leftover template placeholders, dashed lines and empty paragraphs.
    for para in list(doc.paragraphs):
        raw=para.text.strip()
        if raw=='[ ]' or raw=='[]' or (raw and re.fullmatch(r'[.\s…]+',raw)):
            set_para(para,'')
        elif raw.startswith('[') and 'ข้อเสนอแนะ' in raw:
            set_para(para,'ข้อเสนอแนะ (ควรเสริมความรู้และประสบการณ์ด้านใด)\n'+str(a.get('advice') or '').strip())
        for run in para.runs:run.font.color.rgb=RGBColor(0,0,0)
    # Original source combines bracket placeholder and recommendations in one
    # paragraph in some versions. Normalize both sections adjacent to headings.
    ps=list(doc.paragraphs)
    for i,para in enumerate(ps):
        if para.text.strip().startswith('อุปสรรคและปัญหา'):
            set_para(para,'อุปสรรคและปัญหา (ขาดความรู้และประสบการณ์ด้านใด)\n'+str(a.get('problems') or '').strip())
            if i+1<len(ps) and 'ข้อเสนอแนะ' in ps[i+1].text:
                set_para(ps[i+1],'ข้อเสนอแนะ (ควรเสริมความรู้และประสบการณ์ด้านใด)\n'+str(a.get('advice') or '').strip())
        if 'ข้อเสนอแนะ' in para.text and not para.text.strip().startswith('ข้อเสนอแนะ'):
            set_para(para,'ข้อเสนอแนะ (ควรเสริมความรู้และประสบการณ์ด้านใด)\n'+str(a.get('advice') or '').strip())
    _balanced_signature_blocks(doc,a)
    # Any old signing-name line following signature table is obsolete.
    for para in list(doc.paragraphs):
        if para.text.strip().startswith('ชื่อครูฝึก'):
            para._p.getparent().remove(para._p)
    # Single continuous section / remove forced page breaks in the original form.
    for p_el in list(body.xpath('.//w:p')):
        for sect in list(p_el.xpath('./w:pPr/w:sectPr')):sect.getparent().remove(sect)
        for br in list(p_el.xpath('.//w:br')):
            if br.get(qn('w:type'))=='page':br.getparent().remove(br)
    # Compact vertical spacing so the assessment and its sign-off stay close.
    for para in doc.paragraphs:
        para.paragraph_format.space_before=Pt(0)
        para.paragraph_format.space_after=Pt(0)
        para.paragraph_format.line_spacing=1.0
        for run in para.runs:
            if not run._r.xpath('.//w:drawing'):
                run.font.size=Pt(10.5)
    for row in table.rows[:3]:
        for cell in row.cells:
            for para in cell.paragraphs:
                para.paragraph_format.space_before=Pt(0)
                para.paragraph_format.space_after=Pt(0)
                para.paragraph_format.line_spacing=1.0
                for run in para.runs:run.font.size=Pt(9.5)
    for tab in doc.tables:
        if len(tab.columns)==2:
            for row in tab.rows:
                for cell in row.cells:
                    for para in cell.paragraphs:
                        para.paragraph_format.space_before=Pt(0)
                        para.paragraph_format.space_after=Pt(0)
    # Original Word placeholders include multiple empty paragraphs between
    # problems/recommendations/signature; eliminate these vertical gaps.
    for para in list(doc.paragraphs):
        if not para.text.strip() and not para._p.xpath('.//w:drawing'):
            para._p.getparent().remove(para._p)
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    para.paragraph_format.keep_with_next=False
                    para.paragraph_format.keep_together=False
    for para in doc.paragraphs:
        para.paragraph_format.keep_with_next=False
        para.paragraph_format.keep_together=False
    sec.top_margin=Cm(1.2);sec.bottom_margin=Cm(1.2)
    return doc

# V6: modestly improved document rhythm while preserving the official form.
_previous_v6_generate = generate
def generate(a,duties,source_docs):
    d = _previous_v6_generate(a,duties,source_docs)
    for p in d.paragraphs:
        p.paragraph_format.space_before=Pt(0)
        p.paragraph_format.space_after=Pt(2)
        p.paragraph_format.line_spacing=1.05
        if p.text.strip().startswith(('อุปสรรคและปัญหา','ข้อเสนอแนะ')):
            p.paragraph_format.keep_with_next=True
    for table in d.tables:
        if len(table.columns)==2:
            for row in table.rows:
                trPr=row._tr.get_or_add_trPr()
                if trPr.find(qn('w:cantSplit')) is None:trPr.append(OxmlElement('w:cantSplit'))
                for cell in row.cells:
                    for p in cell.paragraphs:
                        p.paragraph_format.space_before=Pt(0)
                        p.paragraph_format.space_after=Pt(0)
    return d
