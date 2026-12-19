"""Compare scientific anchors, actual OOXML, speaker notes and exported PDF."""
import re
import json
import sys
import shutil
import tempfile
import subprocess
import posixpath
from pathlib import Path
from zipfile import ZipFile
from lxml import etree as ET
from deck import Presentation, read, save, digest, check_plan, inventory

def norm(t):
    return re.sub(r"\s+","",str(t)).replace("\u2212","-").replace("％","%")

def contains(literal, text):
    a,b = norm(literal),norm(text)
    if not a:
        return False
    # Keep token boundaries: 7% is not evidence for 17%, and 17 is not 17.5.
    before = r"(?<![\d.,+\-])" if a[0].isdigit() else ""
    after = r"(?!\d|[.,]\d)" if a[-1].isdigit() else ""
    return bool(re.search(before+re.escape(a)+after,b))

def flatten(items):
    for obj in items:
        yield obj
        yield from flatten(obj.get("children",[]))

def tokens(obj):
    parts = [obj.get("text","")]
    for row in obj.get("table",[]):
        parts.extend(row)
    c = obj.get("chart",{})
    parts.extend(c.get("categories",[]))
    parts.append(c.get("title",""))
    for label,values in c.get("series",[]):
        parts.extend([label,*map(str,values)])
    return [str(t) for t in parts if t is not None and str(t).strip()]

def parts(path):
    with ZipFile(path) as z:
        if z.testzip() is not None:
            raise ValueError("corrupt PPTX")
        hashes = {k:digest(z.read(k)) for k in z.namelist()}
        broken = []
        for k in hashes:
            if not k.endswith(".rels"):
                continue
            for rel in ET.fromstring(z.read(k)):
                if rel.get("TargetMode")=="External":
                    continue
                from urllib.parse import unquote
                target = unquote(rel.get("Target","").split("#")[0])
                name = posixpath.normpath(posixpath.join(posixpath.dirname(posixpath.dirname(k)),target)).lstrip("/")
                if name not in hashes:
                    broken.append([k,target])
    return hashes,broken

def notes_themes(path):
    with ZipFile(path) as z:
        used, notes = set(), set()
        for k in z.namelist():
            if k.endswith(".rels"):
                for rel in ET.fromstring(z.read(k)):
                    if rel.get("Type","").endswith("/theme"):
                        parent = posixpath.dirname(posixpath.dirname(k))
                        name = posixpath.normpath(posixpath.join(parent,rel.get("Target"))).lstrip("/")
                        (notes if parent=="ppt/notesMasters" else used).add(name)
        return notes-used

def visual_diff(before,after,out):
    from PIL import Image, ImageChops
    def collect(folder):
        return {int(f.stem.split("-")[-1]):f for f in Path(folder).glob("page-*.png")}
    a,b = collect(before),collect(after)
    if not a or not b:
        raise ValueError("Render both decks to page-N.png first")
    result = []
    for n in sorted(set(a)|set(b)):
        item = dict(page=n)
        if n not in a or n not in b:
            item["state"] = "added" if n not in a else "removed"
        else:
            x,y = [Image.open(files[n]).convert("RGB") for files in (a,b)]
            if x.size!=y.size:
                item["state"] = "different dimensions"
            else:
                delta = ImageChops.difference(x,y)
                item["bbox"] = delta.getbbox()
                item["state"] = "changed" if item["bbox"] else "identical"
                red,green,blue = delta.split()
                mask = ImageChops.lighter(red,ImageChops.lighter(green,blue))
                item["changed_pixels"] = x.width*x.height-mask.histogram()[0]
        result.append(item)
    save(out,result)

def object_map(slide):
    return {o["id"]:o for o in flatten(slide["shapes"])}

def changes(prev, now):
    a,b = object_map(prev),object_map(now)
    result = {}
    for sid in sorted(set(a)|set(b)):
        x,y = a.get(sid,{}), b.get(sid,{})
        diff = {k:[x.get(k),y.get(k)] for k in sorted(set(x)|set(y)) if x.get(k)!=y.get(k) and k!="children"}
        if diff:
            result[sid] = diff
    return result

def get_pdf(path):
    try:
        import fitz
        with fitz.open(str(path)) as doc:
            return [page.get_text() for page in doc]
    except (ImportError,AttributeError):
        pass
    if shutil.which("pdftotext"):
        data = subprocess.check_output(["pdftotext","-layout","-enc","UTF-8",str(path),"-"]).decode("utf-8")
        return data.rstrip("\n").removesuffix("\f").split("\f")
    from pypdf import PdfReader
    return [p.extract_text() or "" for p in PdfReader(path).pages]

def export(deck,folder):
    """Use an isolated profile, never reuse a previous PDF."""
    dest = Path(folder).resolve()
    dest.mkdir(parents=True,exist_ok=True)
    pdf = dest/(Path(deck).stem+".pdf")
    if pdf.exists():
        raise FileExistsError("Use a new export directory")
    office = shutil.which("libreoffice") or shutil.which("soffice")
    if not office:
        raise FileNotFoundError("LibreOffice missing. Use another real renderer.")
    with tempfile.TemporaryDirectory() as profile:
        cmd = [office,"-env:UserInstallation="+Path(profile).as_uri(),"--headless","--convert-to","pdf",
               "--outdir",str(dest),str(Path(deck).resolve())]
        subprocess.run(cmd,check=True,timeout=120)
    if not pdf.is_file() or pdf.stat().st_size<100:
        raise RuntimeError("no PDF produced")
    preview(pdf,dest)

def preview(pdf,dest):
    dest = Path(dest)
    dest.mkdir(exist_ok=True,parents=True)
    if shutil.which("pdftoppm"):
        subprocess.run(["pdftoppm","-scale-to","1440","-png",str(pdf),str(dest/"page")],check=True,timeout=120)
    else:
        import fitz
        with fitz.open(str(pdf)) as doc:
            for i,page in enumerate(doc,1):
                page.get_pixmap(matrix=fitz.Matrix(2,2)).save(str(dest/f"page-{i}.png"))

def audit(plan,deck,pdf=None):
    rows = check_plan(plan)
    p = Presentation(deck)
    inv = inventory(p)
    h,broken = parts(deck)
    base = plan.get("starting")
    template = plan.get("template")
    prev = inventory(Presentation(base))["slides"] if base else []
    report = {"mode":plan["mode"],"files":{},"pages":len(p.slides),"seconds":0,
              "errors":[],"review":[],"diff":[],"source_index":{},"original_index":{},
              "scope":"Structural and literal checks only. Verify meaning, chart units and rendered appearance separately."}
    err, warn = report["errors"],report["review"]
    for label,path in [("deck",deck),("template",template),("starting",base),("pdf",pdf)]:
        if path:
            report["files"][label] = digest(Path(path).read_bytes())
    if broken:
        err.append(["broken relationships",broken])
    if report["pages"]!=len(rows) or report["pages"]!=plan["count"]:
        err.append(["slide count",len(rows),report["pages"],plan["count"]])
    if template:
        t = Presentation(template)
        if (t.slide_width,t.slide_height)!=(p.slide_width,p.slide_height):
            err.append("template dimensions changed")
        th,_ = parts(template)
        keys = ("ppt/slideMasters/","ppt/theme/","ppt/slideLayouts/")
        extra = notes_themes(deck)-set(th)
        report["added_notes_themes"] = sorted(extra)
        report["template_part_changes"] = sorted(k for k in set(th)|set(h) if k.startswith(keys) and k not in extra and th.get(k)!=h.get(k))
        if report["template_part_changes"]:
            warn.append("compare changed master/layout/theme parts, including relationship renumbering")
    if base:
        bh,_ = parts(base)
        report["package_diff"] = sorted(k for k in set(bh)|set(h) if bh.get(k)!=h.get(k))
    if pdf:
        try:
            texts = get_pdf(pdf)
            report["pdf_pages"] = len(texts)
            if len(texts)!=report["pages"]:
                err.append("PDF page count differs")
        except Exception as exc:
            warn.append(["PDF unreadable",str(exc)])
            texts = []
    else:
        warn.append("no PDF examined")
        texts = []
    refkeys = set()
    for r in rows:
        n = r["page"]
        def issue(msg,hard=False):
            (err if hard else warn).append([n,msg])
        if n>len(p.slides):
            issue("missing page",True)
            continue
        now = inv["slides"][n-1]
        objs = list(flatten(now["shapes"]))
        strings = [t for obj in objs for t in tokens(obj)]
        sec = r.get("seconds",0)
        if not isinstance(sec,(float,int)) or sec<0:
            issue("invalid time",True)
        else:
            report["seconds"] += sec
            if not sec:
                issue("zero speaking time")
        for key in ("role","claim","sources"):
            if not r.get(key):
                issue("missing "+key,True)
        if not now["notes"].strip():
            issue("missing speaker notes")
        if "notes" in r and norm(r["notes"])!=norm(now["notes"]):
            issue("notes diverge from plan",True)
        if "layout" in r:
            i,j = r["layout"]
            expected = (t if template else p).slide_masters[i].slide_layouts[j]
            if str(expected.part.partname)!=now["layout_part"]:
                issue("layout mismatch",True)
        for s in r.get("sources",[]):
            loc = s.get("locator","")
            if not loc:
                issue("empty locator",True)
            report["source_index"].setdefault(loc,[]).append(n)
            q = s.get("quote","")
            if s.get("excerpt_file"):
                f = Path(s["excerpt_file"])
                if not f.is_file() or not norm(q) or norm(q) not in norm(f.read_text(encoding="utf-8-sig")):
                    issue("unmatched excerpt "+loc,True)
            elif q:
                issue("quote needs manual comparison "+loc)
            for val in s.get("exact",[]):
                if not contains(val,q):
                    issue(f"anchor {val} absent from quote {loc}",True)
                if not any(contains(val,x) for x in strings):
                    issue(f"anchor {val} absent from slide text or data",True)
        if not r.get("must_show"):
            issue("no visible anchor specified")
        for term in r.get("must_show",[]):
            if not any(contains(term,x) for x in strings):
                issue(f"check native anchor {term}")
            if n<=len(texts) and not contains(term,texts[n-1]):
                issue(f"not extracted from PDF: {term}")
        if n<=len(texts) and ("\ufffd" in texts[n-1] or not texts[n-1].strip()):
            issue("empty or damaged PDF text")
        for obj in now["shapes"]:
            if obj["pt"]:
                x,y,w,height = obj["pt"]
                if min(x,y,inv["size_pt"][0]-x-w,inv["size_pt"][1]-y-height)<-1:
                    issue(f"check bleed id {obj['id']}")
            if "inspect_chart_xml" in obj or "inspect_image" in obj:
                issue("verify unsupported object "+str(obj["id"]))
        for item in r.get("items",[]):
            if "chart" in item:
                c = item["chart"]
                if not any(o.get("chart",{}).get("series")==c["series"] and
                           o["chart"]["categories"]==[str(x) for x in c["categories"]] for o in objs):
                    issue("chart categories or values differ from plan",True)
        refs = list(r.get("refs",[])) + [it["copy"] for it in r.get("items",[]) if "copy" in it]
        if plan["mode"]=="edit" and n<=len(prev):
            before = prev[n-1]
            delta = changes(before,now)
            notes_changed = before["notes"]!=now["notes"]
            report["diff"].append({"page":n,"objects":delta,"notes_changed":notes_changed,
                                  "reason":r.get("reason","")})
            if r.get("locked") and before!=now:
                issue("locked content changed",True)
            if r.get("locked"):
                part = str(p.slides[n-1].part.partname).lstrip("/")
                if part in report["package_diff"]:
                    issue("locked slide XML changed")
            allowed = set(r.get("allow_ids",[])) | {e["id"] for e in r.get("edits",[])}
            if set(delta)-allowed:
                issue("unplanned changed IDs "+str(sorted(set(delta)-allowed)))
            if notes_changed and "notes" not in r:
                issue("unplanned note change",True)
            for op in r.get("edits",[]):
                dest = object_map(now).get(op["id"],{})
                if not any(op["after"] in x for x in tokens(dest)):
                    issue("edit result missing for id "+str(op["id"]),True)
            refs += [[n,k] for k in object_map(before) if k in object_map(now)]
        else:
            report["diff"].append({"page":n,"layout":now["layout_part"],"refs":refs,
                                   "reason":r.get("reason","new slide"),"ids":[o["id"] for o in objs]})
        for pg,sid in refs:
            key = f"{pg}:{sid}"
            if not (1<=pg<=len(prev)) or sid not in object_map(prev[pg-1]):
                issue("invalid starting reference "+key,True)
            if (pg,sid,n) not in refkeys:
                report["original_index"].setdefault(key,[]).append(n)
                refkeys.add((pg,sid,n))
    if report["seconds"]>plan["seconds"] or (plan.get("exact_time") and abs(report["seconds"]-plan["seconds"])>0.01):
        err.append(["duration",report["seconds"],plan["seconds"]])
    if base:
        for orig in prev:
            for sid,obj in object_map(orig).items():
                if not (tokens(obj) or "image" in obj or "chart_sha" in obj):
                    continue
                key = f"{orig['page']}:{sid}"
                target = report["original_index"].get(key,[])
                if not target:
                    warn.append(["unmapped original",key])
                elif plan.get("verbatim"):
                    mapped = [o for k in target for o in flatten(inv["slides"][k-1]["shapes"])]
                    vals = [norm(x) for o in mapped for x in tokens(o)]
                    if any(norm(x) not in vals for x in tokens(obj)):
                        warn.append(["check original wording or data",key])
                    if "image" in obj and not any(o.get("image")==obj["image"] for o in mapped):
                        warn.append(["check original image",key])
    from inspectors import check_native
    check_native(p,plan,report)
    report["files"]["plan_canonical"] = digest(json.dumps(plan,sort_keys=True,ensure_ascii=False).encode("utf-8"))
    return report

if __name__=="__main__":
    op,*args = sys.argv[1:]
    if op=="export":
        export(*args)
    elif op=="diff":
        visual_diff(*args)
    elif op=="preview":
        preview(*args)
    elif op=="check":
        plan,deck,out,*pdf = args
        result = audit(read(plan),deck,*pdf)
        save(out,result)
        print("pages",result["pages"],"seconds",result["seconds"],"errors",len(result["errors"]),"review",len(result["review"]))
        sys.exit(1 if result["errors"] else 0)
    else:
        sys.exit("review.py check plan.json deck.pptx audit.json [deck.pdf] | export deck.pptx fresh-dir | preview deck.pdf dir")
