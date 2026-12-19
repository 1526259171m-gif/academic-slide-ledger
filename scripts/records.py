"""Derive review records from the actual deck. Leave contract decisions to the author."""
from pathlib import Path
import json
import sys
from deck import Presentation, notes, read, save, inventory, digest, need

def records(plan,report,deck,out):
    need(report["files"].get("plan_canonical")==digest(json.dumps(plan,sort_keys=True,ensure_ascii=False).encode("utf-8")), "plan changed since audit")
    need(report["files"]["deck"]==digest(Path(deck).read_bytes()), "audit is stale")
    dest = Path(out)
    dest.mkdir(exist_ok=True,parents=True)
    p = Presentation(deck)
    actual = inventory(p)["slides"]
    pages,changes = [],[]
    bypage = {r["page"]:r for r in plan["slides"]}
    for i,sl in enumerate(p.slides,1):
        r = bypage.get(i,{})
        page = actual[i-1]
        row = {k:r.get(k) for k in ("page","role","claim","seconds","must_show","sources",
                                   "uncertainty","uncertainty_visible","bindings","transition","reason","refs","checks",
                                   "claims","layout_decision","derivations","preservation") if k in r}
        row["verified_locations"] = [v for v in report.get("evidence_bindings",[]) if v["page"]==i]
        row["page"] = i
        row["layout_part"] = page["layout_part"]
        row["notes"] = notes(sl)
        row["objects"] = page["shapes"]
        pages.append(row)
        changes.append({"page":i,"from_seconds":sum(v["seconds"] or 0 for v in pages[:-1] if "seconds" in v),
                        "seconds":row.get("seconds"),"role":r.get("role"),"claim":r.get("claim"),
                        "transition":r.get("transition"),"notes":row["notes"]})
    save(dest/"content_map.json",pages)
    save(dest/"timing.json",changes)
    save(dest/"changes.json",{k:report[k] for k in ("diff","source_index","original_index","package_diff",
                            "files","template_part_changes","added_notes_themes") if k in report})
    save(dest/"checks.json",report)

def verify(case,result,*required):
    inp = read(case)
    obj = read(result)
    need("case_id" in inp and obj.get("case_id")==inp["case_id"],"case_id mismatch")
    contract = inp.get("output_contract")
    if isinstance(contract,list) and all(isinstance(k,str) for k in contract):
        required = (*required,*contract)
    elif isinstance(contract,dict) and isinstance(contract.get("required"),list):
        required = (*required,*contract["required"])
    need(required,"Pass the exact required root field names after result.json")
    missing = [k for k in required if k not in obj]
    need(not missing,f"missing root keys {missing}")
    for k in ("editable_source","export_artifact"):
        if isinstance(obj.get(k),str) and obj[k]:
            f = Path(result).parent/obj[k]
            need(f.is_file() and f.stat().st_size>0,f"missing artifact {f}")
            if f.suffix.lower()==".pptx":
                Presentation(f)
            if f.suffix.lower()==".pdf":
                need(f.read_bytes().startswith(b"%PDF-"),f"bad PDF {f}")
    print("Checked case ID, listed root keys and simple nonempty artifact paths only. Review types and meaning.")

if __name__=="__main__":
    op,*args=sys.argv[1:]
    if op=="write":
        plan,report,deck,out=args
        records(read(plan),read(report),deck,out)
    elif op=="verify":
        verify(*args)
    else:
        sys.exit("records.py write plan.json audit.json deck.pptx records-dir | verify case.json result.json [extra required keys...]")
