"""One version per run. Keep failed builds, record evidence, never auto-certify."""
import argparse
from datetime import datetime,timezone
from pathlib import Path
import json
import shutil
from time import monotonic
import sys
from PIL import Image,ImageDraw
from compose import compile_plan
from deck import build,read,save,need
from review import audit,preview,export,visual_diff
from records import records

def sheets(folder):
    images=sorted(folder.glob("page-*.png"),key=lambda f:int(f.stem.split("-")[-1]))
    need(images,"no rendered pages")
    for start in range(0,len(images),6):
        group=images[start:start+6]
        out=Image.new("RGB",(1240,380*((len(group)+1)//2)),"#e5e9ee")
        labels=ImageDraw.Draw(out)
        for i,path in enumerate(group):
            x,y=i%2*620,i//2*380
            with Image.open(path) as img:
                img.thumbnail((598,340))
                out.paste(img,(x+(620-img.width)//2,y+26))
            labels.text((x+12,y+6),f"Page {start+i+1}",fill="#163453")
        out.save(folder/f"overview-{start//6+1}.png")

def execute(args):
    root=Path(args.out)
    root.mkdir(parents=True,exist_ok=False)
    deck=root/"presentation.pptx"
    pdf=root/"presentation.pdf"
    details={"argv":sys.argv,"start":datetime.now(timezone.utc).isoformat(),"steps":[]}
    start=monotonic()
    def log(name,**extra):
        details["steps"].append(dict(step=name,elapsed_s=round(monotonic()-start,3),**extra))
        save(root/"run.json",details)
    try:
        plan=compile_plan(read(args.spec))
        save(root/"plan.json",plan)
        log("compiled",pages=len(plan["slides"]))
        if args.deck:
            shutil.copyfile(args.deck,deck)
        else:
            build(plan,deck)
        log("wrote PPTX")
        initial=audit(plan,deck)
        save(root/"preflight.json",initial)
        log("preflight",errors=initial["errors"],review=initial["review"])
        if args.draft:
            records(plan,initial,deck,root/"records")
            print("Draft only. Read preflight.json. No PDF generated.")
            return 1 if initial["errors"] else 0
        if args.pdf:
            need(args.deck,"--pdf must accompany its matching --deck")
            need(Path(args.pdf).read_bytes().startswith(b"%PDF-"),"not a PDF file")
            shutil.copyfile(args.pdf,pdf)
            preview(pdf,root)
            log("rasterized supplied PDF")
        else:
            export(deck,root)
            log("LibreOffice PDF and PNG export")
        sheets(root)
        result=audit(plan,deck,pdf)
        if args.original_render:
            visual_diff(args.original_render,root,root/"visual-diff.json")
            locked={s["page"] for s in plan["slides"] if s.get("locked")}
            for diff in read(root/"visual-diff.json"):
                if diff["page"] in locked and diff["state"]!="identical":
                    result["review"].append(["locked page render differs",diff])
        records(plan,result,deck,root/"records")
        summary={k:result.get(k) for k in ("pages","seconds","pdf_pages","errors","review")}
        log("audit and records",**summary)
        print(json.dumps(summary,ensure_ascii=False)[:2400])
        print("Review overview images, individual pages and records/checks.json. Author final result against the actual contract.")
        return 1 if result["errors"] else 0
    except Exception as exc:
        log("failure",error=str(exc))
        raise

if __name__=="__main__":
    cli=argparse.ArgumentParser(description=__doc__)
    cli.add_argument("spec")
    cli.add_argument("out",help="new version directory")
    cli.add_argument("--draft",action="store_true")
    cli.add_argument("--deck",help="audit an existing or manually refined slide deck instead of building")
    cli.add_argument("--pdf",help="matching real export of --deck instead of LibreOffice")
    cli.add_argument("--original-render",help="folder of aligned page-N.png images for visual diff")
    sys.exit(execute(cli.parse_args()))
