"""Generate only synthetic practice artifacts in a fresh directory. Never use as case data."""
import os
import sys
from pathlib import Path
from tempfile import TemporaryDirectory
from copy import deepcopy
from PIL import Image
from deck import Presentation, save, build, get_shape, inventory, digest, notes, read
from review import audit, contains

def demo():
    template = Presentation()
    template.slides.add_slide(template.slide_layouts[0]).shapes.title.text = "Sample to remove"
    template.save("target.pptx")
    # A different page shape tests real template migration.
    wide = Presentation()
    wide.slide_width = 12192000
    wide.save("wide.pptx")
    Path("source.txt").write_text("Pilot A: 17% returned. Pilot B: 23% returned. Descriptive only.",encoding="utf-8")
    Image.new("RGB",(200,100),(40,100,130)).save("sample.png")
    proof = [{"locator":"source.txt line 1","excerpt_file":"source.txt",
              "quote":"Pilot A: 17% returned. Pilot B: 23% returned.","exact":["17%","23%"]}]
    chart = {"kind":"column","categories":["A","B"],"series":[["Return rate",[0.17,0.23]]],
             "labels":True,"format":"0%","min":0,"max":0.3}
    plan = {"mode":"create","template":"target.pptx","count":2,"seconds":60,"exact_time":True,
      "slides":[
        {"page":1,"layout":[0,5],"seconds":35,"role":"result","claim":"Pilot B had a higher observed return rate.",
         "sources":proof,"must_show":["17%","23%"],"notes":"Read the two rates. This is descriptive. Next, consider what is unknown.",
         "items":[{"slot":0,"text":"Observed return was 17% in A and 23% in B","pt":26},
                  {"box":[60,120,600,300],"chart":chart,"name":"Return rates"},
                  {"box":[60,446,600,42],"text":"Source: pilot record, line 1. Descriptive only.","pt":14}]},
        {"page":2,"layout":[0,5],"seconds":25,"role":"limitation","claim":"No causal conclusion",
         "sources":proof,"must_show":["17%","23%","Descriptive only"],
         "notes":"We lack the denominators and assignment mechanism. Request both before making an inference.",
         "items":[{"slot":0,"text":"Descriptive only","pt":30},
                  {"box":[60,125,600,135],"table":[["Pilot","Returned"],["A","17%"],["B","23%"]]},
                  {"box":[60,305,600,90],"text":"The record gives no denominators or allocation details.","pt":21},
                  {"box":[60,432,600,42],"text":"Source: pilot record, line 1.","pt":14}]}]}
    build(plan,"create.pptx")
    save("create.json",plan)
    result = audit(plan,"create.pptx")
    if result["errors"]:
        raise RuntimeError(result)
    p = Presentation("create.pptx")
    assert len(p.slides)==2 and p.slides[0].shapes[1].has_chart
    assert p.slides[1].shapes[1].has_table and notes(p.slides[0])
    para = p.slides[1].shapes[2].text_frame.paragraphs[0]
    para.runs[0].text = "The record gives no deno"
    span = para.add_run()
    span.text = "minators or allocation details."
    span.font.italic = True
    p.save("starting.pptx")
    s2 = p.slides[1].shapes
    edit = dict(mode="edit",starting="starting.pptx",template="target.pptx",count=2,seconds=60,slides=[])
    for r in plan["slides"]:
        edit["slides"].append({k:v for k,v in r.items() if k not in ("items","layout","notes")})
    edit["slides"][0]["locked"]=True
    edit["slides"][1].update(reason="clarify sample size and label",edits=[
        {"id":s2[2].shape_id,"before":"denominators","after":"sample sizes"},
        {"id":s2[1].shape_id,"cell":[0,0],"before":"Pilot","after":"Cohort"}])
    build(edit,"edit.pptx")
    save("edit.json",edit)
    report = audit(edit,"edit.pptx")
    assert not report["errors"] and not report["diff"][0]["objects"], report
    p = Presentation("edit.pptx")
    assert p.slides[1].shapes[2].text_frame.paragraphs[0].runs[1].font.italic
    for r in plan["slides"]:
        r["items"] = [dict({k:v for k,v in obj.items() if k in ("slot","box","pt")},
                           copy=[r["page"],shape.shape_id])
                      for obj,shape in zip(r["items"],p.slides[r["page"]-1].shapes)]
    plan["slides"][0]["items"][1]["chart_options"] = {"labels":True,"format":"0%","min":0,"max":0.3}
    plan["slides"][1]["items"].append({"image":"sample.png","box":[760,125,140,100]})
    plan.update(mode="adapt",template="wide.pptx",starting="edit.pptx",verbatim=True)
    save("adapt.json",plan)
    build(plan,"adapt.pptx")
    report = audit(plan,"adapt.pptx")
    assert not report["errors"] and len(report["original_index"])==7, report
    assert not [w for w in report["review"] if isinstance(w,list) and "original" in str(w)],report
    pic = Presentation("adapt.pptx").slides[1].shapes[-1]
    assert abs(pic.width/pic.height-2)<0.001
    assert not contains("7%","17%") and not contains("17","17.5")
    bad = deepcopy(plan)
    bad["seconds"]=59
    bad["slides"][0]["sources"]=[dict(proof[0],exact=["7%"],quote="Pilot A: 7% returned.")]
    bad["slides"][0]["items"][1]={"box":[60,120,600,300],"chart":dict(chart,series=[["Return rate",[.17,.24]]])}
    problems = audit(bad,"adapt.pptx")
    for expected in ["duration","unmatched excerpt","anchor 7%","chart categories","unmapped original"]:
        assert expected in str(problems), expected
    wrong = deepcopy(edit)
    wrong["slides"][1]["edits"][0]["before"]="not present"
    try:
        build(wrong,"invalid.pptx")
    except ValueError as e:
        assert "expected one match" in str(e)
    else:
        raise AssertionError("wrong precondition accepted")
    tamper = Presentation("edit.pptx")
    tamper.slides[0].shapes.title.text = "Different"
    tamper.save("tampered.pptx")
    assert "locked content" in str(audit(edit,"tampered.pptx")["errors"])
    print("PASS create, edit, adapt, 7 mapped objects, aspect, protected content, source, chart, timing, missing reference and span guard")

if __name__=="__main__":
    if len(sys.argv)>1:
        Path(sys.argv[1]).mkdir(parents=True,exist_ok=False)
        os.chdir(sys.argv[1])
        demo()
    else:
        with TemporaryDirectory() as folder:
            previous = Path.cwd()
            try:
                os.chdir(folder)
                demo()
            finally:
                os.chdir(previous)
