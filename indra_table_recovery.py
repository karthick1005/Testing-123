#!/usr/bin/env python3
"""Indra JSONL + original PDF -> editable DOCX. Geometry only from PDF.
Usage: python indra_table_recovery.py input.pdf input.jsonl output.docx --dpi 300
Requires: pymupdf python-docx beautifulsoup4. See --help.
"""
import argparse
import io
import json
import re
import sys
from dataclasses import dataclass, field
from difflib import SequenceMatcher
from pathlib import Path
from statistics import median

import pymupdf as fitz
from bs4 import BeautifulSoup
from docx import Document
from docx.shared import Pt, Inches
from docx.oxml import OxmlElement
from docx.enum.table import WD_TABLE_ALIGNMENT


@dataclass
class Cell:
    r: int
    c: int
    rs: int = 1
    cs: int = 1
    text: str = ''
    header: bool = False


@dataclass
class Grid:
    page: int
    box: object
    nr: int
    nc: int
    widths: list
    cells: list
    origin: str
    last_page: int = -1
    last_box: object = None
    repeated_header: bool = False

    def __post_init__(self):
        self.last_page = self.page
        self.last_box = self.box


@dataclass
class Token:
    box: object
    text: str
    line: int


def center(b):
    return fitz.Point((b.x0+b.x1)/2, (b.y0+b.y1)/2)


def overlap(a, b):
    return (a & b).get_area() / max(a.get_area(), 1e-8)


def label(b):
    return re.sub(r'[^a-z]', '', str(b.get('label', '')).lower())


FURNITURE = {'pageheader', 'pagefooter', 'pagenumber', 'header', 'footer'}


def clean(s):
    return re.sub(r'\s+', ' ', str(s or '')).strip()


def box_of(obj, scale):
    b = obj.get('box', obj.get('bbox'))
    if not isinstance(b, (list, tuple)) or len(b) != 4:
        raise ValueError(f'Expected four-coordinate Indra box, got {b!r}')
    return fitz.Rect([float(v)/scale for v in b])


def tokens(record, scale):
    out = []
    for i, ln in enumerate(record.get('lines', [])):
        words = ln.get('words')
        if clean(ln.get('text')) and not words:
            # Keep the line for ordinary text; refuse to use it as a word
            # inside a table because it could span multiple columns.
            out.append(Token(box_of(ln, scale), clean(ln['text']), -i-1))
        else:
            for w in words or []:
                if clean(w.get('text')):
                    out.append(Token(box_of(w, scale), clean(w['text']), i))
    return out


def join_tokens(items):
    if not items:
        return ''
    # OCR sometimes splits the same physical text line into separate lines.
    # Group spatially, then order the words left to right within each group.
    heights = [w.box.height for w in items if w.box.height > 0]
    tolerance = max(1.0, median(heights)*0.45) if heights else 2.0
    groups = []
    for w in sorted(items, key=lambda w: (center(w.box).y, w.box.x0)):
        y = center(w.box).y
        if not groups or abs(y-groups[-1][0]) > tolerance:
            groups.append((y, [w]))
        else:
            groups[-1][1].append(w)
    return '\n'.join(' '.join(w.text for w in sorted(g, key=lambda w:w.box.x0))
                     for _, g in groups)


def edges(values, tolerance=2.0):
    result = []
    for x in sorted(values):
        if not result or x-result[-1] > tolerance:
            result.append(x)
    return result


def index_near(values, x):
    return min(range(len(values)), key=lambda i: abs(values[i]-x))


def ruling_paths(page):
    """Ignore filled text-background rectangles that can masquerade as grids."""
    out = []
    for path in page.get_drawings():
        items=[]
        for item in path['items']:
            if item[0]=='re':
                r=item[1]
                thin=min(r.width,r.height)<=3 and max(r.width,r.height)>=5
                if thin or ('s' in path['type'] and max(r.width,r.height)>=5):
                    items.append(item)
            elif item[0]=='l' and 's' in path['type']:
                a,b=item[1:3]
                if min(abs(a.x-b.x),abs(a.y-b.y))<=.5:
                    items.append(item)
        if items:
            out.append(dict(path,items=items))
    return out


def recover_geometry(page, page_index, words, report):
    grids = []
    # Default lines strategy matters: lines_strict misses some of Unit-4's
    # vertical borders. No table.extract() or page.get_text() is used.
    for t in page.find_tables(strategy='lines', paths=ruling_paths(page)).tables:
        if t.col_count < 2 or t.row_count < 2:
            continue
        rect = fitz.Rect(t.bbox)
        raw = [fitz.Rect(c) for c in t.cells if c is not None]
        if not raw:
            continue
        xs = edges([v for c in raw for v in (c.x0,c.x1)])
        ys = edges([v for c in raw for v in (c.y0,c.y1)])
        nr, nc = len(ys)-1, len(xs)-1
        if nr < 2 or nc < 2 or nr > 2000 or nc > 100:
            continue
        placements, used = [], set()
        for c in raw:
            r, r2 = index_near(ys,c.y0), index_near(ys,c.y1)
            k, k2 = index_near(xs,c.x0), index_near(xs,c.x1)
            area = {(i,j) for i in range(r,r2) for j in range(k,k2)}
            if not area or area & used:
                placements = []
                break
            used.update(area)
            placements.append((Cell(r,k,r2-r,k2-k,header=(r==0)),c))
        if not placements or len(used) != nr*nc:
            report.append({'page':page_index+1,'event':'geometry_skipped','reason':'irregular grid','bbox':list(rect)})
            continue
        inside = [w for w in words if center(w.box) in rect]
        if not inside or any(w.line < 0 for w in inside):
            raise ValueError(f'Page {page_index+1}: table region lacks word-level OCR; regenerate with --words or OCR the individual cells.')
        buckets = [[] for _ in placements]
        for w in inside:
            scores = [overlap(w.box,c) for _,c in placements]
            i = max(range(len(scores)),key=scores.__getitem__)
            if scores[i] <= 0:
                raise ValueError(f'Page {page_index+1}: OCR word outside cell geometry: {w.text!r}')
            if scores[i] < .65:
                report.append({'page':page_index+1,'event':'ambiguous_word','word':w.text,'overlap':round(scores[i],3)})
            buckets[i].append(w)
        for (c,_), bucket in zip(placements,buckets):
            c.text = join_tokens(bucket)
        widths = [(xs[i+1]-xs[i])/(xs[-1]-xs[0]) for i in range(nc)]
        g = Grid(page_index,rect,nr,nc,widths,[c for c,_ in placements],'pdf_geometry')
        grids.append(g)
        report.append({'page':page_index+1,'event':'geometry_table','rows':nr,'cols':nc,'bbox':list(rect),'ocr_words':len(inside)})
    return grids


def html_grid(tag, page, rect):
    rows = [r for r in tag.find_all('tr') if r.find_parent('table') is tag]
    used, cells = set(), []
    for r, row in enumerate(rows):
        c = 0
        for node in row.find_all(['td','th'], recursive=False):
            while (r,c) in used:
                c += 1
            rs,cs = int(node.get('rowspan',1)),int(node.get('colspan',1))
            if rs < 1 or cs < 1 or r+rs > len(rows) or c+cs > 100:
                raise ValueError('Unsupported HTML span')
            area = {(i,j) for i in range(r,r+rs) for j in range(c,c+cs)}
            if area & used:
                raise ValueError('Overlapping HTML cells')
            used.update(area)
            # Preserve br line breaks without treating every inline tag as a line.
            for br in node.find_all('br'):
                br.replace_with('\n')
            cells.append(Cell(r,c,rs,cs,node.get_text().strip(),node.name=='th'))
            c += cs
    if not used:
        raise ValueError('Empty HTML table')
    nc = max(c for _,c in used)+1
    return Grid(page,rect,len(rows),nc,[1/nc]*nc,cells,'indra_html')


def first_row(g):
    cells = sorted((c for c in g.cells if c.r==0), key=lambda c:c.c)
    if len(cells)!=g.nc or any(c.rs!=1 or c.cs!=1 for c in cells):
        return None
    return [re.sub(r'[^\w]+','',c.text.casefold()) for c in cells]


def continuation(a,b, heights):
    if a.last_page+1 != b.page or a.nc != b.nc:
        return False
    if a.last_box.y1 < .80*heights[a.last_page] or b.box.y0 > .20*heights[b.page]:
        return False
    # Compare relative column widths, not absolute X: mirrored margins are common.
    if a.origin==b.origin=='pdf_geometry' and max(abs(x-y) for x,y in zip(a.widths,b.widths)) > .06:
        return False
    if abs(a.last_box.width-b.box.width)/max(a.last_box.width,b.box.width) > .12:
        return False
    h1,h2 = first_row(a),first_row(b)
    # Conservative: automatically join only a repeated, simple, nonempty header.
    if not h1 or not h2 or not all(h1) or not all(h2) or b.nr<2:
        return False
    return all(SequenceMatcher(None,x,y).ratio() >= .82 for x,y in zip(h1,h2))


def stitch(events,heights,report):
    out = []
    for item in events:
        if isinstance(item,Grid) and out and isinstance(out[-1],Grid) and continuation(out[-1],item,heights):
            a = out[-1]
            offset = a.nr-1
            for c in item.cells:
                if c.r > 0:
                    a.cells.append(Cell(c.r+offset,c.c,c.rs,c.cs,c.text,False))
            a.nr += item.nr-1
            a.last_page,a.last_box = item.page,item.box
            a.repeated_header = True
            report.append({'event':'stitched','first_page':a.page+1,'next_page':item.page+1,'rows':a.nr,'cols':a.nc})
        else:
            out.append(item)
    return out


def page_events(page, record, i, scale, report):
    words = tokens(record,scale)
    if record.get('source')=='error':
        raise ValueError(f'Indra failed on page {i+1}: {record.get("note")}')
    if record.get('rotation',0) or record.get('vertical') or page.rotation:
        raise ValueError(f'Page {i+1}: rotated/vertical page needs coordinate transformation; normalize before OCR.')
    if words and any(w.box.x1>page.rect.width+5 or w.box.y1>page.rect.height+5 for w in words):
        raise ValueError(f'Page {i+1}: OCR coordinates do not fit PDF; check --dpi.')
    grids = recover_geometry(page,i,words,report)
    blocks = record.get('blocks') or [dict(label='Text',bbox=l['box'],text=l['text']) for l in record.get('lines',[])]
    events, emitted = [], set()
    for b in blocks:
        kind = label(b)
        if kind in FURNITURE:
            continue
        rect = box_of(b,scale)
        text = str(b.get('text') or '')
        # Isolated numeric running page numbers can be mislabeled as Text.
        if (re.fullmatch(r'\d{1,4}', text.strip()) and
            (rect.y0 > .90*page.rect.height or rect.y1 < .08*page.rect.height) and
            not any(overlap(rect,g.box)>.05 for g in grids)):
            continue
        if not text.strip() and kind not in {'picture','figure','image'}:
            continue
        hits = [(j,g) for j,g in enumerate(grids) if overlap(rect,g.box)>.05 or overlap(g.box,rect)>.05]
        # Insert recovered tables when the first overlapping block is encountered.
        # For blocks combining prose and table, retain only OCR words outside tables.
        if hits:
            before,after = [],[]
            top = min(g.box.y0 for _,g in hits)
            for w in words:
                if center(w.box) in rect and not any(center(w.box) in g.box for g in grids):
                    (before if center(w.box).y<top else after).append(w)
            if before:
                events.append(('text',i,join_tokens(before),kind,rect))
            for j,g in sorted(hits,key=lambda pair:pair[1].box.y0):
                if j not in emitted:
                    events.append(g); emitted.add(j)
            if after:
                events.append(('text',i,join_tokens(after),kind,rect))
            continue
        # Insert a missed table that precedes this block but had no matching block.
        for j,g in enumerate(grids):
            if j not in emitted and g.box.y1 <= rect.y0:
                events.append(g); emitted.add(j)
        if kind in {'picture','figure','image'}:
            events.append(('picture',i,'',kind,rect))
        elif '<table' in text.lower():
            soup = BeautifulSoup(text,'html.parser')
            for tag in soup.find_all('table'):
                if tag.find_parent('table') is None:
                    events.append(html_grid(tag,i,rect))
        else:
            events.append(('text',i,text,kind,rect))
    events.extend(g for j,g in enumerate(grids) if j not in emitted)
    return events


def add_table(doc,g):
    t = doc.add_table(rows=g.nr,cols=g.nc)
    t.style = 'Table Grid'; t.autofit=False
    t.alignment=WD_TABLE_ALIGNMENT.CENTER
    s=doc.sections[-1]
    width=s.page_width-s.left_margin-s.right_margin
    for j,w in enumerate(g.widths):
        t.columns[j].width=int(width*w)
        for row in t.rows:
            row.cells[j].width=int(width*w)
    for c in g.cells:
        if c.rs>1 or c.cs>1:
            t.cell(c.r,c.c).merge(t.cell(c.r+c.rs-1,c.c+c.cs-1))
    for c in g.cells:
        cell=t.cell(c.r,c.c)
        # OCR line breaks reflect original wrapping; allow Word to reflow.
        cell.text=clean(c.text)
        for p in cell.paragraphs:
            p.paragraph_format.space_after=Pt(3)
            for run in p.runs:
                run.bold=c.header
                run.font.size=Pt(10)
    if g.repeated_header or any(c.header for c in g.cells if c.r==0):
        t.rows[0]._tr.get_or_add_trPr().append(OxmlElement('w:tblHeader'))
    # Let Word paginate naturally, rather than creating a table per source page.
    return t


def render_doc(events,pdf,output):
    doc=Document()
    s=doc.sections[0]
    s.page_width=Inches(8.27); s.page_height=Inches(11.69)
    s.left_margin=s.right_margin=Inches(.75)
    normal=doc.styles['Normal']; normal.font.name='Calibri'; normal.font.size=Pt(11)
    for item in events:
        if isinstance(item,Grid):
            add_table(doc,item)
            continue
        typ,i,text,kind,rect=item
        if typ=='picture':
            clip=rect & pdf[i].rect
            if not clip.is_empty:
                pix=pdf[i].get_pixmap(matrix=fitz.Matrix(2,2),clip=clip,alpha=False)
                doc.add_picture(io.BytesIO(pix.tobytes('png')),width=Pt(min(clip.width,480)))
            continue
        if not text.strip():
            continue
        # A lightweight Markdown cleanup; full inline styling is not reproduced.
        text=re.sub(r'^#{1,6}\s+','',text.strip())
        text=re.sub(r'\*\*(.*?)\*\*',r'\1',text)
        if kind in {'sectionheader','heading','title','sectionheading'}:
            doc.add_heading(clean(text),level=1 if kind=='title' else 2)
        else:
            doc.add_paragraph(text)
    doc.save(output)


def convert(pdf_path,jsonl_path,output,dpi=300,report_path=None):
    with fitz.open(pdf_path) as pdf:
        records=[json.loads(x) for x in Path(jsonl_path).read_text(encoding='utf-8').splitlines() if x.strip()]
        if [r.get('page') for r in records] != list(range(len(pdf))):
            raise ValueError('JSONL must contain exactly one record per PDF page, in zero-based order.')
        if any(r.get('source') not in (None,'ocr') for r in records):
            raise ValueError('Expected OCR-only JSONL. Run Indra with --mode ocr.')
        report,events=[],[]
        for i,r in enumerate(records):
            events.extend(page_events(pdf[i],r,i,dpi/72,report))
        events=stitch(events,[p.rect.height for p in pdf],report)
        render_doc(events,pdf,output)
    rp=Path(report_path or str(Path(output).with_suffix('.report.json')))
    rp.write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding='utf-8')
    for e in report:
        if e['event'] in {'geometry_table','stitched','geometry_skipped'}:
            print(json.dumps(e,ensure_ascii=False))
    print(f'Saved {output}; diagnostics: {rp}')


def main():
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('pdf');p.add_argument('jsonl');p.add_argument('output')
    p.add_argument('--dpi',type=float,default=300,help='Must match Indra OCR PDF render DPI')
    p.add_argument('--report',help='Optional path for JSON diagnostics')
    a=p.parse_args()
    if a.dpi<=0:p.error('--dpi must be positive')
    try: convert(a.pdf,a.jsonl,a.output,a.dpi,a.report)
    except (ValueError,KeyError) as e:
        sys.exit(f'Conversion stopped: {e}')

if __name__=='__main__':main()
