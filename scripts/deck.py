"""Academic Slide Ledger 3.0 | inspect, build and surgically revise PPTX."""
import collections.abc
import hashlib
import json
import os
import sys
import zipfile
from pathlib import Path
from io import BytesIO
from lxml import etree as ET
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import MSO_AUTO_SIZE, MSO_ANCHOR
from pptx.util import Pt
from pptx.oxml.ns import qn

def need(ok, reason):
    if not ok:
        raise ValueError(reason)

def read(path):
    return json.loads(Path(path).read_text(encoding="utf-8-sig"))

def save(path, value):
    Path(path).write_text(json.dumps(value, ensure_ascii=False, indent=2), encoding="utf-8")

def digest(data):
    return hashlib.sha256(data).hexdigest()

def notes(sl):
    if sl.has_notes_slide and sl.notes_slide.notes_text_frame is not None:
        return sl.notes_slide.notes_text_frame.text
    return ""

def all_shapes(container):
    for s in container.shapes:
        yield s
        if s.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from all_shapes(s)

def box(s):
    vals = [s.left, s.top, s.width, s.height]
    if None not in vals:
        return [round(x / 12700, 2) for x in vals]

def chart_data(s):
    chart = s.chart
    data = {"type": str(chart.chart_type), "series": []}
    try:
        data["categories"] = [str(c.label) for c in chart.plots[0].categories]
    except (AttributeError, ValueError, TypeError):
        data["categories"] = []
    for v in chart.series:
        data["series"].append([v.name, list(v.values)])
    if chart.has_title:
        data["title"] = chart.chart_title.text_frame.text
    return data

def describe(s):
    d = dict(id=s.shape_id, name=s.name, pt=box(s), kind=str(s.shape_type))
    if s.is_placeholder:
        d.update(slot=s.placeholder_format.idx, role=str(s.placeholder_format.type))
    if s.has_text_frame:
        d["text"] = s.text
    if s.has_table:
        d["table"] = [[c.text for c in row.cells] for row in s.table.rows]
    if s.has_chart:
        try:
            d["chart"] = chart_data(s)
        except Exception as exc:
            d["inspect_chart_xml"] = str(exc)
        d["chart_sha"] = digest(s.chart.part.blob)
    if s._element.tag == qn("p:pic"):
        try:
            d["image"] = s.image.sha1
            d["crop"] = [s.crop_left, s.crop_right, s.crop_top, s.crop_bottom]
        except Exception as exc:
            d["inspect_image"] = str(exc)
    if s.shape_type == MSO_SHAPE_TYPE.GROUP:
        d["children"] = [describe(x) for x in s.shapes]
    return d

def inventory(p):
    layouts = [{"layout":[i,j], "name":l.name, "part":str(l.part.partname),
                "slots":[describe(s) for s in l.placeholders]}
               for i,m in enumerate(p.slide_masters) for j,l in enumerate(m.slide_layouts)]
    return {"size_pt":[p.slide_width/12700, p.slide_height/12700],
            "layouts":layouts, "slides":[{"page":i, "notes":notes(s),
            "layout_part":str(s.slide_layout.part.partname),
            "shapes":[describe(x) for x in s.shapes]} for i,s in enumerate(p.slides,1)]}

def get_shape(sl, key):
    matches = [s for s in all_shapes(sl) if s.shape_id == key]
    need(len(matches)==1, f"missing or ambiguous id {key}")
    return matches[0]

def source(p, ref):
    page, sid = ref
    need(1 <= page <= len(p.slides), f"invalid source page {page}")
    return get_shape(p.slides[page-1], sid)

def replace_span(frame, old, new):
    """Preserve surrounding XML and run styles, including matches spanning runs."""
    need(old and old != new and "\n" not in new, "supply a real one-paragraph edit")
    hits = []
    for para in frame.paragraphs:
        runs = list(para.runs)
        value = "".join(r.text for r in runs)
        if old in value:
            need(para.text == value, "field or break in matched paragraph: edit XML explicitly")
            start = value.index(old)
            need(value.find(old,start+1) < 0, f"ambiguous match {old!r}")
            hits.append((runs,start))
    need(len(hits)==1, f"expected one match for {old!r}, got {len(hits)}")
    runs, start = hits[0]
    end, offset = start+len(old), 0
    for run in runs:
        text = run.text
        tail = offset + len(text)
        if tail>start and offset<end:
            run.text = text[:max(0,start-offset)] + (new if offset<=start else "") + text[max(0,end-offset):]
        offset = tail

def edit(sl, op):
    s = get_shape(sl, op["id"])
    if "cell" in op:
        s = s.table.cell(*op["cell"])
    replace_span(s.text_frame, op["before"], op["after"])

def write_text(frame, text, pt=None, custom=False):
    frame.clear()
    if custom:
        frame.word_wrap = True
        frame.auto_size = MSO_AUTO_SIZE.NONE
    for j,line in enumerate(text.split("\n") if isinstance(text,str) else text):
        para = frame.add_paragraph() if j else frame.paragraphs[0]
        if isinstance(line,str):
            line = dict(text=line)
        para.text = line["text"]
        para.level = line.get("level",0)
        size = line.get("pt",pt)
        if size:
            para.font.size = Pt(size)
        if "bold" in line:
            para.font.bold = line["bold"]

def write_table(sl, rect, data, pt):
    need(data and data[0] and all(len(row)==len(data[0]) for row in data), "ragged table")
    s = sl.shapes.add_table(len(data),len(data[0]),*rect)
    for i,row in enumerate(data):
        for j,val in enumerate(row):
            c = s.table.cell(i,j)
            c.text = str(val)
            c.vertical_anchor = MSO_ANCHOR.MIDDLE
            for para in c.text_frame.paragraphs:
                para.font.size = Pt(pt)
                if i==0:
                    para.font.bold = True
    return s

KINDS = {"column":"COLUMN_CLUSTERED", "bar":"BAR_CLUSTERED", "line":"LINE_MARKERS", "pie":"PIE"}
def write_chart(sl, rect, data, pt):
    kind = data["kind"]
    need(kind in KINDS, "unsupported chart, use a native specialist writer")
    cd = CategoryChartData()
    cd.categories = data["categories"]
    fmt = data.get("format","General")
    need(data["categories"] and data["series"],"empty chart")
    for name,values in data["series"]:
        need(len(values)==len(cd.categories), "length mismatch in "+name)
        cd.add_series(name,values,number_format=fmt)
    s = sl.shapes.add_chart(getattr(XL_CHART_TYPE,KINDS[kind]), *rect, cd)
    chart = s.chart
    chart.font.size = Pt(pt)
    chart.has_legend = len(data["series"])>1 or kind=="pie"
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
    if data.get("title"):
        chart.has_title = True
        chart.chart_title.text_frame.text = data["title"]
    if kind != "pie":
        axis = chart.value_axis
        if "gridlines" in data:
            axis.has_major_gridlines = data["gridlines"]
        if "min" in data:
            axis.minimum_scale = data["min"]
        if "max" in data:
            axis.maximum_scale = data["max"]
        axis.tick_labels.number_format = fmt
    if data.get("labels"):
        plot = chart.plots[0]
        plot.has_data_labels = True
        plot.data_labels.number_format = fmt
        plot.data_labels.font.size = Pt(pt)
    return s

def fill(sl, item, original):
    d = dict(item)
    if "copy" in d:
        src = source(original,d["copy"])
        if src._element.tag == qn("p:pic"):
            d["image"] = BytesIO(src.image.blob)
        elif src.has_table:
            need(not any(c.is_merge_origin for c in src.table.iter_cells()), "merged table needs manual migration")
            d["table"] = describe(src)["table"]
        elif src.has_chart:
            cd = chart_data(src)
            kind = next((k for k,v in KINDS.items() if cd["type"].split()[0]==v), None)
            need(kind and len(src.chart.plots)==1, "complex chart requires custom handling")
            cd.update(kind=kind)
            cd.update(d.get("chart_options",{}))
            d["chart"] = cd
        elif src.has_text_frame:
            d["text"] = src.text
        else:
            raise ValueError("unsupported copy, inspect source")
    need(sum(k in d for k in ("text","table","image","chart"))==1, "one content key per object")
    need(("slot" in d) != ("box" in d), "choose one slot or box")
    ph = sl.placeholders[d["slot"]] if "slot" in d else None
    if ph is not None and "text" in d:
        write_text(ph.text_frame,d["text"],d.get("pt"))
        return ph
    coords = box(ph) if ph is not None else d["box"]
    need(coords and min(coords[2:])>0, f"missing or invalid bounds for {d}")
    rect = [Pt(x) for x in coords]
    if ph is not None:
        ph._element.getparent().remove(ph._element)
    if "text" in d:
        s = sl.shapes.add_textbox(*rect)
        write_text(s.text_frame,d["text"],d.get("pt",18),True)
        if d.get("center_y"):
            s.text_frame.vertical_anchor=MSO_ANCHOR.MIDDLE
    elif "image" in d:
        x,y,w,h = rect
        s = sl.shapes.add_picture(d["image"],x,y)
        scale = min(w/s.width,h/s.height)
        s.width,s.height = int(scale*s.width),int(scale*s.height)
        s.left,s.top = x+(w-s.width)//2,y+(h-s.height)//2
    elif "table" in d:
        s = write_table(sl,rect,d["table"],d.get("pt",15))
    else:
        s = write_chart(sl,rect,d["chart"],d.get("pt",14))
    if d.get("name"):
        s.name = d["name"]
    return s

def check_plan(plan):
    rows = plan["slides"]
    need(rows and [r["page"] for r in rows]==list(range(1,len(rows)+1)), "use ordered 1-based pages")
    need(plan["mode"] in ("create","edit","adapt"), "mode create/edit/adapt")
    return rows

def build(plan, output):
    rows = check_plan(plan)
    editing = plan["mode"]=="edit"
    base = plan["starting"] if editing else plan["template"]
    original = Presentation(plan["starting"]) if plan.get("starting") else None
    need(plan["mode"]=="create" or original is not None, "starting deck required")
    out = Path(output)
    for key in ("template","starting"):
        if plan.get(key):
            need(out.resolve()!=Path(plan[key]).resolve(),"protect input")
    p = Presentation(base)
    if editing:
        need(len(rows)==len(p.slides), "edit preserves slide count, use custom reorder if authorized")
    else:
        ids = p.slides._sldIdLst
        for sid in list(ids):
            p.part.drop_rel(sid.rId)
            ids.remove(sid)
    for r in rows:
        n = r["page"]
        try:
            if editing:
                sl = p.slides[n-1]
                if r.get("locked"):
                    need(not (r.get("edits") or r.get("items") or "notes" in r),"locked slide mutation")
                    continue
                for op in r.get("edits",[]):
                    edit(sl,op)
            else:
                need(not r.get("edits"),"edits require edit mode")
                i,j = r["layout"]
                sl = p.slides.add_slide(p.slide_masters[i].slide_layouts[j])
            slots = set()
            for obj in r.get("items",[]):
                if "slot" in obj:
                    need(obj["slot"] not in slots,"duplicate slot")
                    slots.add(obj["slot"])
                fill(sl,obj,original)
            if "notes" in r:
                sl.notes_slide.notes_text_frame.text = r["notes"]
        except Exception as exc:
            raise ValueError(f"page {n}: {exc}") from exc
    tmp = out.with_suffix(".staging.pptx")
    need(not tmp.exists(),f"inspect previous stage {tmp} before retry")
    p.save(tmp)
    need(len(Presentation(tmp).slides)==len(rows), "failed reopen")
    os.replace(tmp,out)

if __name__=="__main__":
    if len(sys.argv)==4 and sys.argv[1]=="scan":
        save(sys.argv[3],inventory(Presentation(sys.argv[2])))
    elif len(sys.argv)==4 and sys.argv[1]=="build":
        build(read(sys.argv[2]),sys.argv[3])
    else:
        sys.exit("deck.py scan input.pptx inventory.json | deck.py build plan.json final.pptx")
