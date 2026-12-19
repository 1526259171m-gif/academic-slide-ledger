"""Synthetic scientific talk, executable regression tests and failure injection."""
from copy import deepcopy
from io import BytesIO
from pathlib import Path
import os
import sys
from zipfile import ZipFile,ZIP_DEFLATED
from deck import Presentation,save,build
from compose import compile_plan
from review import audit

def fixture():
    template=Presentation()
    template.slide_width=12192000
    # Explicitly define a wide teaching layout while creating this synthetic fixture.
    for ph in template.slide_layouts[1].placeholders:
        if ph.placeholder_format.idx in (0,1):
            title=ph.placeholder_format.idx==0
            ph.left,ph.width=609600,10972800
            ph.top,ph.height=(254000,1092200) if title else (1524000,4572000)
    template.save("template.pptx")
    quote="第 4 周，甲组 17%，乙组 23%。只报告观察比例，未报告样本量。"
    Path("extract.txt").write_text(quote,encoding="utf-8")
    facts={k:{"locator":"模拟记录 · 表 1 · "+label,"excerpt_file":"extract.txt","quote":part,
              "value":value,"context":[label],"visible":True}
           for k,label,value,part in [("a","甲组","17%","甲组 17%"),("b","乙组","23%","乙组 23%")]}
    chart={"kind":"column","categories":["甲组","乙组"],"series":[["第 4 周观察比例",
           ["{{a:number}}","{{b:number}}"]]],"format":"0%","labels":True,"min":0,"max":.30,"gridlines":False}
    return {"mode":"create","template":"template.pptx","seconds":75,"exact_time":True,"count":2,
            "facts":facts,"required_evidence":["rate-a","rate-b"],"slides":[
      {"page":1,"layout":[0,1],"role":"比较观察结果","weight":3,
       "claim":"第 4 周乙组的观察比例高于甲组","uncertainty_visible":"不能推断因果",
       "items":[{"slot":0,"text":"第 4 周，乙组观察比例为 {{b}}，甲组为 {{a}}","pt":27}],
       "flow":{"body_slot":1,"gap":18,"citation":"模拟记录  ·  表 1  ·  第 4 周观察比例",
               "panels":[{"name":"rate-chart","chart":chart,"min_w":345,"min_h":200},
                         {"text":"两组观察比例相差 6 个百分点。这个差值只描述本次记录，不能推断因果。","pt":21}]},
       "notes":"先看图中的两根柱子。甲组为 {{a}}，乙组为 {{b}}。乙组减去甲组，差值为 6 个百分点。这里比较的是同一时间点的观察比例，不能把差值解释为干预效果。下一页说明还缺哪些数据。",
       "must_show":["{{a}}","{{b}}","不能推断因果"],"checks":{"difference":"23% − 17% = 6 个百分点"}},
      {"page":2,"layout":[0,1],"role":"限制与下一步","weight":2,"claim":"缺少样本量，难以判断估计精度",
       "sources":[{"locator":"模拟记录 · 表 1 · 表注","quote":"未报告样本量","excerpt_file":"extract.txt"}],
       "items":[{"slot":0,"text":"样本量未知，无法从比例判断估计精度","pt":27}],
       "flow":{"body_slot":1,"gap":20,"citation":"模拟记录  ·  表 1  ·  表注",
               "panels":[{"name":"rates","table":[["组别","第 4 周"],["甲组","{{a}}"],["乙组","{{b}}"]],"pt":18},
                         {"text":"复核前请补充两组的总人数和事件数，再估计不确定性。","pt":21}]},
       "bindings":[{"id":"rate-a","name":"rates","terms":["甲组","{{a}}"]},
                   {"id":"rate-b","name":"rates","terms":["乙组","{{b}}"]}],
       "must_show":["样本量未知","{{a}}","{{b}}"],"uncertainty_visible":"样本量未知",
       "notes":"同样的百分比可以来自不同规模的样本。仅凭表中两行记录无法还原人数。请先核对原始计数，再讨论区间估计。"}]}

def rewrite(raw,fn):
    out=BytesIO()
    with ZipFile(BytesIO(raw)) as z, ZipFile(out,"w",ZIP_DEFLATED) as dest:
        for k in z.namelist():
            dest.writestr(k,fn(k,z.read(k)))
    return out.getvalue()

def run():
    spec=fixture()
    plan=compile_plan(spec)
    save("spec.json",spec)
    save("plan.json",plan)
    build(plan,"clean.pptx")
    clean=audit(plan,"clean.pptx")
    assert not clean["errors"] and clean["review"]==["no PDF examined"],clean
    assert sum(r["seconds"] for r in plan["slides"])==75
    assert len(clean["workbook_cells"][0]["cells"])==5
    for name,expected in [("swap","table cell mismatch"),("overlap","intersecting objects"),
                          ("cache","chart cache and workbook disagree"),("limit","missing visible qualification")]:
        p=Presentation("clean.pptx")
        sl=p.slides[1]
        table=next(s for s in sl.shapes if s.has_table)
        text=next(s for s in sl.shapes if "复核前" in getattr(s,"text",""))
        if name=="swap":
            table.table.cell(1,1).text="23%"
            table.table.cell(2,1).text="17%"
        if name=="overlap":
            text.left,text.top=table.left,table.top
        if name=="limit":
            sl.shapes.title.text="下一步"
        path=Path(name+".pptx")
        if name=="cache":
            path.write_bytes(rewrite(Path("clean.pptx").read_bytes(),lambda k,v:
                rewrite(v,lambda n,b:b.replace(b"0.17<",b"0.71<") if n.endswith("sheet1.xml") else b)
                if k.endswith(".xlsx") else v))
        else:
            p.save(path)
        result=audit(plan,path)
        problems=str(result["review"]+result["errors"])
        assert expected in problems,problems
        if name=="swap":
            assert "uncovered evidence IDs" in problems
    for key in ["overfull","source"]:
        invalid=deepcopy(spec)
        if key=="overfull":
            invalid["slides"][0]["flow"]["panels"][1]["text"]="模拟文本"*500
        else:
            invalid["facts"]["a"]["value"]="7%"
        try:
            compile_plan(invalid)
        except ValueError as e:
            assert ("no fit" if key=="overfull" else "unsupported fact") in str(e)
        else:
            raise AssertionError(key+" should have failed")
    print("PASS source, time, layout, table, row bindings, caveat and workbook. Synthetic example only.")

if __name__=="__main__":
    path=Path(sys.argv[1])
    path.mkdir(exist_ok=False,parents=True)
    os.chdir(path)
    run()
