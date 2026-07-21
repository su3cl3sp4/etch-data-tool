from __future__ import annotations
from pathlib import Path
import argparse, json, sqlite3
from .analysis import apply_review, export_review
from .generate_samples import generate_samples
from .pipeline import inspect_directory
from .import_service import import_directory
from .reports import export_tcad, write_reports

def build_parser() -> argparse.ArgumentParser:
    parser=argparse.ArgumentParser(prog="etch-data-tool",description="Offline synthetic-first Excel ETL")
    sub=parser.add_subparsers(dest="command",required=True)
    p=sub.add_parser("generate-samples"); p.add_argument("--output",type=Path,default=Path("sample_data"))
    p=sub.add_parser("inspect"); p.add_argument("input",type=Path); p.add_argument("--output",type=Path,default=Path("output/inspect"))
    p=sub.add_parser("import"); p.add_argument("input",type=Path); p.add_argument("--database",type=Path,default=Path("data/etch_data.db")); p.add_argument("--output",type=Path,default=Path("output/import"))
    p=sub.add_parser("report"); p.add_argument("--database",type=Path,required=True)
    p=sub.add_parser("export-tcad"); p.add_argument("input",type=Path); p.add_argument("--output",type=Path,default=Path("output/tcad"))
    p=sub.add_parser("export-review"); p.add_argument("--database",type=Path,required=True); p.add_argument("--output",type=Path,required=True); p.add_argument("--text",default="")
    p=sub.add_parser("apply-review"); p.add_argument("--database",type=Path,required=True); p.add_argument("--input",type=Path,required=True); p.add_argument("--reviewer",default="local_user")
    return parser

def main(argv: list[str]|None=None) -> int:
    args=build_parser().parse_args(argv)
    if args.command=="generate-samples": print(f"generated {len(generate_samples(args.output))} synthetic files in {args.output}"); return 0
    if args.command=="report":
        with sqlite3.connect(args.database) as con:
            tables=[row[0] for row in con.execute("SELECT name FROM sqlite_master WHERE type='table' ORDER BY name")]
            print(json.dumps({table:con.execute(f'SELECT COUNT(*) FROM "{table}"').fetchone()[0] for table in tables},indent=2)); return 0
    if args.command=="export-review":
        print(export_review(args.database,args.output,args.text)); return 0
    if args.command=="apply-review":
        print(json.dumps(apply_review(args.database,args.input,args.reviewer),ensure_ascii=False,indent=2)); return 0
    if args.command=="import":
        result,report=import_directory(args.input,args.database); write_reports(result,args.output,report); print(json.dumps(report,indent=2)); return 0
    result=inspect_directory(args.input)
    if args.command=="inspect": write_reports(result,args.output); print(f"inspected {len(result['files'])} files"); return 0
    if args.command=="export-tcad": export_tcad(result,args.output); print(f"exported TCAD preprocessing records to {args.output}"); return 0
    return 2

if __name__=="__main__": raise SystemExit(main())
