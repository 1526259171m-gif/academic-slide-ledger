"""Compile evidence tokens, time budgets and safe template regions to an ordinary deck plan."""
from copy import deepcopy
from decimal import Decimal
from functools import lru_cache
from pathlib import Path
import math
import re
import sys
import unicodedata
from PIL import ImageFont
from deck import Presentation, box, need, read, save, build
from review import contains,norm

TAG = re.compile(r"\{\{([A-Za-z_][A-Za-z_0-9.-]*)(:number)?\}\}")
def expand(obj, facts, used):
    if isinstance(obj,list):
        return [expand(x,facts,used) for x in obj]
    if isinstance(obj,dict):
        return {k:expand(v,facts,used) for k,v in obj.items()}
    if not isinstance(obj,str):
        return obj
    def get(m):
        key = m[1]
        need(key in facts,"no source for "+key)
        used.add(key)
        return facts[key]["value"]
    m=TAG.fullmatch(obj)
    if m and m[2]:
        v=norm(get(m))
        need(re.fullmatch(r"[-+]?\d+(?:\.\d+)?%?",v),"ambiguous plotted number "+v)
        return float(Decimal(v.rstrip("%"))/(100 if v.endswith("%") else 1))
    need(":number}}" not in obj,"number token must occupy a whole chart value")
    return TAG.sub(get,obj)

def bind_facts(plan):
    facts=plan.get("facts",{})
    for key,f in facts.items():
        need(isinstance(f["value"],str) and f["locator"] and contains(f["value"],f["quote"]), "unsupported fact "+key)
        for term in f.get("context",[]):
            need(contains(term,f["quote"]), "missing quote context "+key)
        if f.get("excerpt_file"):
            text=Path(f["excerpt_file"]).read_text(encoding="utf-8-sig")
            need(norm(f["quote"]) in norm(text),"quote absent in excerpt for "+key)
    for i,row in enumerate(plan["slides"]):
        used=set()
        r=expand(row,facts,used)
        for key in sorted(used):
            f=facts[key]
            source={k:f[k] for k in ("locator","quote","excerpt_file","context") if k in f}
            source.update(fact=key,verbatim=f["value"])
            if f.get("visible"):
                source["exact"]=[f["value"]]
            if source not in r.setdefault("sources",[]):
                r["sources"].append(source)
        plan["slides"][i]=r

def allocate(plan):
    rows=plan["slides"]
    todo=[r for r in rows if "seconds" not in r]
    if not todo:
        return
    available=plan["seconds"]-sum(r.get("seconds",0) for r in rows)
    need(isinstance(available,int) and available>=len(todo),"need whole seconds for unassigned pages")
    weights=[r.get("weight",1) for r in todo]
    need(all(w>0 for w in weights),"weights must be positive")
    shares=[1+(available-len(todo))*w/sum(weights) for w in weights]
    seconds=[math.floor(t) for t in shares]
    order=sorted(range(len(todo)),key=lambda i:seconds[i]-shares[i])
    for i in order[:available-sum(seconds)]:
        seconds[i]+=1
    for r,s in zip(todo,seconds):
        r["seconds"]=s

@lru_cache(maxsize=48)
def font_file(path,pt):
    return ImageFont.truetype(path,int(pt*2)) if path else None

def measured_height(text,pt,width,font=None):
    """Conservative estimate before rendering, with optional real type metrics."""
    f=font_file(font,pt)
    def length(word):
        if f:
            return f.getlength(word)/2
        return sum((1.02 if unicodedata.east_asian_width(c) in "WF" else .59)*pt for c in word)
    limit=width-17
    if limit<2*pt:
        return float("inf")
    lines=0
    for line in text.split("\n"):
        lines+=1
        total=0
        for token in re.findall(r"[a-zA-Z0-9.+%/-]+|\s+|.",line):
            w=length(token)
            if w>limit:
                return float("inf")
            if total+w>limit:
                total=0
                lines+=1
            if total or not token.isspace():
                total+=w
    return math.ceil(lines*pt*1.38+11)

def height(obj,w,font):
    if "text" in obj:
        return measured_height(obj["text"],obj.get("pt",18),w,font)
    if "table" in obj:
        rows=obj["table"]
        return len(rows)*max(measured_height(str(cell),obj.get("pt",15),w/len(row),font)
                             for row in rows for cell in row)
    return obj.get("min_h",150)

def layout(plan,slide,p):
    flow=slide.pop("flow")
    need(plan["mode"]!="edit" and not slide.get("locked"),"do not reflow protected slides")
    i,j=slide["layout"]
    layout=p.slide_masters[i].slide_layouts[j]
    ph={s.placeholder_format.idx:s for s in layout.placeholders}
    if "region" in flow:
        area=flow["region"]
    else:
        area=box(ph[flow["body_slot"]])
    need(area,"no safe region, specify region in points")
    x,y,w,h=area
    need(x>=0 and y>=0 and x+w<=p.slide_width/12700+.1 and y+h<=p.slide_height/12700+.1,
         "region outside template")
    font=plan.get("font_file")
    gap=flow.get("gap",12)
    need(gap>=0,"negative gap")
    items=slide.setdefault("items",[])
    footer=flow.get("citation")
    if footer:
        pt=flow.get("citation_pt",12)
        fh=measured_height(footer,pt,w,font)
        need(fh+gap<h,"citation exceeds region")
        items.append({"name":"Evidence citation","box":[x,y+h-fh,w,fh],"text":footer,"pt":pt})
        h-=fh+gap
    panels=flow["panels"]
    need(1<=len(panels)<=2,"use one or two panels per region")
    for obj in panels:
        need(not any(k in obj for k in ("box","slot","copy")),"flow needs direct panel content")
        need("text" not in obj or isinstance(obj["text"],str),"flow text must be a string")
    candidates=[]
    if len(panels)==1:
        candidates.append(("full",[[x,y,w,h]]))
    else:
        for split in flow.get("ratios",[.62,.55,.5,.45,.38]):
            need(0<split<1,"invalid split")
            left=(w-gap)*split
            top=(h-gap)*split
            candidates.extend([("columns",[[x,y,left,h],[x+left+gap,y,w-gap-left,h]]),
                               ("stack",[[x,y,w,top],[x,y+top+gap,w,h-gap-top]])])
    best=None
    for mode,rects in candidates:
        if flow.get("orientation") and flow["orientation"]!=mode:
            continue
        scores=[]
        for panel,rect in zip(panels,rects):
            pw,ph=rect[2:]
            min_w=panel.get("min_w",235 if "chart" in panel else 104)
            if pw<min_w or ph<=0:
                break
            need_h=max(panel.get("min_h",0),height(panel,pw,font))
            if need_h>ph:
                break
            scores.append(need_h/ph)
        if len(scores)==len(panels):
            score=max(scores)+.08*(max(scores)-min(scores))
            if best is None or score<best[0]:
                best=(score,mode,rects)
    need(best is not None,"page %s: no fit at requested type sizes. Shorten prose, widen region or rebalance pages."%slide["page"])
    slide["layout_decision"]={"orientation":best[1],"region":area,"gap":gap,"tested":len(candidates)}
    for panel,rect in zip(panels,best[2]):
        if best[1]=="columns" and "text" in panel:
            panel.setdefault("center_y",True)
        items.append(dict(panel,box=[round(v,2) for v in rect]))

def compile_plan(data):
    plan=deepcopy(data)
    bind_facts(plan)
    allocate(plan)
    if any("flow" in s for s in plan["slides"]):
        p=Presentation(plan["template"])
        for slide in plan["slides"]:
            if "flow" in slide:
                layout(plan,slide,p)
    return plan

if __name__=="__main__":
    if len(sys.argv) not in (3,4):
        sys.exit("compose.py spec.json plan.json [presentation.pptx]")
    plan=compile_plan(read(sys.argv[1]))
    save(sys.argv[2],plan)
    if len(sys.argv)==4:
        build(plan,sys.argv[3])
