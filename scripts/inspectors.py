"""Native checks on the saved deck, independent of the plan renderer."""
from io import BytesIO
from zipfile import ZipFile
import re
import posixpath
from math import isclose
from lxml import etree as ET
from deck import all_shapes, box, describe, qn

C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
X = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"

def range_cells(ref):
    name,addr = ref.rsplit("!",1)
    name = name.strip("'").replace("''","'")
    m = re.fullmatch(r"([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?",addr.replace("$",""))
    if not m:
        raise ValueError("non-A1 chart range "+ref)
    a,y,b,z = m.groups()
    if b and b!=a:
        if y!=z or len(a)!=1 or len(b)!=1 or ord(b)<ord(a):
            raise ValueError("nonstandard horizontal range "+ref)
        return name,[chr(i)+y for i in range(ord(a),ord(b)+1)]
    if not 0<=int(z or y)-int(y)<50000:
        raise ValueError("oversized or reversed range")
    return name,[a+str(i) for i in range(int(y),int(z or y)+1)]

def workbook(blob):
    with ZipFile(BytesIO(blob)) as z:
        def xml(path):
            return ET.fromstring(z.read(path))
        def value(node):
            return "".join(x.text or "" for x in node.iter(X+"t"))
        shared = [value(si) for si in xml("xl/sharedStrings.xml")] if "xl/sharedStrings.xml" in z.namelist() else []
        targets = {r.get("Id"):r.get("Target") for r in xml("xl/_rels/workbook.xml.rels")}
        result = {}
        for sheet in xml("xl/workbook.xml").iter(X+"sheet"):
            path = posixpath.normpath(posixpath.join("xl",targets[sheet.get(R+"id")])).lstrip("/")
            if not path.startswith("xl/worksheets/"):
                continue
            cells = result[sheet.get("name")] = {}
            for cell in xml(path).iter(X+"c"):
                v = cell.findtext(X+"v")
                if cell.get("t")=="s":
                    v = shared[int(v)]
                if cell.get("t")=="inlineStr":
                    v = value(cell)
                cells[cell.get("r")] = (v,cell.find(X+"f") is not None)
        return result

def verify_chart(shape):
    part = shape.chart.part
    root = ET.fromstring(part.blob)
    link = root.find(C+"externalData")
    if link is None:
        raise ValueError("no linked workbook")
    data = workbook(part.related_part(link.get(R+"id")).blob)
    checks,errors,review = [],[],[]
    for tag in ("numRef","strRef"):
        for ref in root.iter(C+tag):
            address = ref.findtext(C+"f")
            sheet,cells = range_cells(address)
            cache = ref.find(C+tag.replace("Ref","Cache"))
            if cache is None:
                review.append("no chart cache for "+address)
                continue
            values = {int(pt.get("idx")):pt.findtext(C+"v") for pt in cache.findall(C+"pt")}
            if any(i>=len(cells) for i in values):
                errors.append(["cache out of range",address])
            for i,key in enumerate(cells):
                actual,formula = data[sheet].get(key,(None,False))
                visible = values.get(i)
                if formula:
                    review.append("recalculate formula "+sheet+"!"+key)
                same = actual==visible
                if tag=="numRef" and visible is not None and actual is not None:
                    try:
                        same = isclose(float(visible),float(actual),rel_tol=1e-12,abs_tol=0)
                    except ValueError:
                        same = False
                record = [sheet+"!"+key,visible,actual]
                checks.append(record)
                if not same:
                    errors.append(["chart cache and workbook disagree",*record])
    if not checks:
        review.append("no cache cells checked")
    return checks,errors,review

def occupied(s):
    return s.has_chart or s.has_table or s._element.tag==qn("p:pic") or bool(getattr(s,"text","").strip())

def overlaps(sl, allowed):
    # Native coordinates only, avoiding false alarms for backgrounds and empty slots.
    objs = [(s.shape_id,box(s)) for s in sl.shapes if occupied(s) and box(s)]
    for i,(a,(x,y,w,h)) in enumerate(objs):
        for b,(u,v,r,t) in objs[:i]:
            if [a,b] in allowed or [b,a] in allowed:
                continue
            dx,dy = min(x+w,u+r)-max(x,u),min(y+h,v+t)-max(y,v)
            if dx>2 and dy>2 and dx*dy>0.025*min(w*h,r*t):
                yield ["intersecting objects",a,b,"pt",round(dx,1),round(dy,1)]

def check_native(p,plan,report):
    from review import norm,contains
    report["workbook_cells"] = []
    report["evidence_bindings"] = []
    seen = set()
    for r,sl in zip(plan["slides"],p.slides):
        n=r["page"]
        def error(*message):
            report["errors"].append([n,*message])
        def flag(*message):
            report["review"].append([n,*message])
        for warning in overlaps(sl,r.get("intentional_overlaps",[])):
            flag(*warning)
        shapes = list(all_shapes(sl))
        objects = [describe(s) for s in shapes]
        for o in shapes:
            if o.has_chart:
                try:
                    cells,errors,warnings = verify_chart(o)
                    report["workbook_cells"].append({"page":n,"id":o.shape_id,"cells":cells})
                    for detail in errors:
                        error(o.shape_id,*detail)
                    for detail in warnings:
                        flag(o.shape_id,detail)
                except Exception as exc:
                    flag("inspect embedded data",o.shape_id,str(exc))
        for item in r.get("items",[]):
            if "table" in item:
                expected = [[norm(v) for v in row] for row in item["table"]]
                candidates = [o for o in objects if "table" in o and
                              (not item.get("name") or o["name"]==item["name"])]
                if not any(expected==[[norm(v) for v in row] for row in o["table"]] for o in candidates):
                    if len(candidates)==1:
                        actual = candidates[0]["table"]
                        for i,row in enumerate(expected):
                            for j,val in enumerate(row):
                                got = actual[i][j] if i<len(actual) and j<len(actual[i]) else None
                                if got is None or norm(got)!=val:
                                    error("table cell mismatch",candidates[0]["id"],[i,j],val,got)
                    error("table differs in content, order or shape",item.get("name","unnamed"))
            if "text" in item:
                lines = item["text"]
                text = lines if isinstance(lines,str) else "\n".join(x if isinstance(x,str) else x["text"] for x in lines)
                if not any(norm(o.get("text",""))==norm(text) and
                           ("slot" not in item or item["slot"]==o.get("slot")) for o in objects):
                    flag("planned text changed",text[:90])
        for claim in r.get("claims",[]):
            key = claim["id"]
            refs = claim.get("locators",[])
            if not refs or not set(refs).issubset({s.get("locator") for s in r.get("sources",[])}):
                error("claim does not resolve to page sources", key)
            if not claim.get("statement") or not claim.get("boundary"):
                flag("claim needs a statement and inference boundary",key)
            if not any(b.get("id")==key for b in r.get("bindings",[])):
                flag("verify claim location manually",key)
        for bind in r.get("bindings",[]):
            # A claim belongs to a particular object or a particular row, not just the page.
            key = bind["id"]
            matches = []
            for obj in objects:
                if "shape" in bind and bind["shape"]!=obj["id"]:
                    continue
                if "name" in bind and bind["name"]!=obj["name"]:
                    continue
                if "slot" in bind and bind["slot"]!=obj.get("slot"):
                    continue
                groups = [obj.get("text","")]
                if "table" in obj:
                    groups = [" | ".join(row) for row in obj["table"]]
                for idx,group in enumerate(groups):
                    if bind.get("terms") and all(contains(term,group) for term in bind["terms"]):
                        matches.append({"id":obj["id"],"row":idx if "table" in obj else None})
            if not matches:
                error("evidence absent from its intended text or row",key,bind.get("terms"))
            else:
                seen.add(key)
            report["evidence_bindings"].append({"page":n,"key":key,"matches":matches})
        if r.get("uncertainty_visible"):
            visible = [o.get("text","") for o in objects]
            visible += [c for o in objects for row in o.get("table",[]) for c in row]
            if not any(contains(r["uncertainty_visible"],s) for s in visible):
                error("missing visible qualification",r["uncertainty_visible"])
    missing = set(plan.get("required_evidence",[]))-seen
    if missing:
        report["errors"].append(["uncovered evidence IDs",sorted(missing)])
