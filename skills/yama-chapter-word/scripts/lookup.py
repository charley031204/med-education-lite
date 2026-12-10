"""Look up questions in the IR without reading the whole rawmd.

Examples:
    python lookup.py --ir ir.json --id <id> --id <id>          # full text of these ids
    python lookup.py --ir ir.json --grep "심잡음|murmur"          # regex over stem and lines
    python lookup.py --ir ir.json --year "23(2)" --round 1차 --brief  # one line per question
    python lookup.py --ir ir.json --id <id> --hidden             # also show hidden lines
    python lookup.py --ir ir.json --id <id> --show-images "<image folder>"   # print image paths
    python lookup.py --ir ir.json --review --ids-file ids.txt    # review items of selected ids
Filters combine with AND. --year matches the printed year label ("23(2)", "23", "연도미상").
--year-tag 23 matches every label of that tag year ("23", "23(1)" and "23(2)").
"""
import argparse
import json
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from yama_ir import history_line, load_ir, year_key  # noqa: E402


def matches(q, args, pattern):
    if args.id and q["id"] not in args.id:
        return False
    if args.ids and q["id"] not in args.ids:
        return False
    if args.year and q["year"] not in args.year:
        return False
    if args.year_tag and year_key(q["year"]) not in args.year_tag:
        return False
    if args.round and q["round_raw"] not in args.round:
        return False
    if args.type and q["type"] not in args.type:
        return False
    if args.source and q["source"] not in args.source:
        return False
    if pattern:
        text = q["stem"] + "\n" + "\n".join(line.get("text", "") for line in q["lines"])
        if not pattern.search(text):
            return False
    if args.review and not any((line.get("review") or line["kind"] == "correction") and "override" not in line
                               for line in q["lines"]) and not set(q["flags"]) - {"trailing_hidden"}:
        return False
    return True


def show(q, hidden, image_root, previous):
    head = (f"## {q['id']}  [{q['year']}|{q['round_raw'] or '-'}|{q['type']}|no {q['source_no'] or '-'}"
            f"|{q['source']} p.{q['page']}]  {history_line([q])}")
    print(head)
    print(f"   heading: {' > '.join(q['heading_path'][-2:])}")
    if q.get("professor_raw") or q.get("professor_lines"):
        print(f"   professor: csv={q.get('professor_raw') or '-'} lines={q.get('professor_lines', [])}")
    if q["flags"]:
        print(f"   flags: {q['flags']}")
    if previous is not None:
        carried = [line.get("text", "") for line in previous["lines"] if line.get("trailing")]
        if carried:
            print("   previous block trailing text (may be this question's shared case):")
            for text in carried:
                print(f"   ~ {text[:200]}")
    print(f"Q. {q['stem']}")
    for index, line in enumerate(q["lines"]):
        printed = line.get("print", True)
        if line["kind"] == "blank" or (not printed and not hidden):
            continue
        mark = " " if printed else "x"
        note = f" <{line['review']}>" if line.get("review") else ""
        if line["kind"] == "image":
            names = ", ".join(i["file"] for i in line["images"])
            if image_root:
                names = ", ".join(str(Path(image_root) / i["file"]) for i in line["images"])
            print(f"{mark}{index:3d} [image] {names} {line.get('text', '')}{note}")
        else:
            print(f"{mark}{index:3d} [{line['kind']}] {line.get('text', '')}{note}")
    print()


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")  # Korean JSON on cp949 consoles
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    parser.add_argument("--ir", required=True)
    parser.add_argument("--id", action="append")
    parser.add_argument("--ids-file")
    parser.add_argument("--grep")
    parser.add_argument("--year", action="append")
    parser.add_argument("--year-tag", action="append", type=int)
    parser.add_argument("--round", action="append")
    parser.add_argument("--type", action="append")
    parser.add_argument("--source", action="append")
    parser.add_argument("--review", action="store_true")
    parser.add_argument("--hidden", action="store_true")
    parser.add_argument("--brief", action="store_true")
    parser.add_argument("--json", action="store_true")
    parser.add_argument("--show-images")
    args = parser.parse_args()
    args.ids = None
    if args.ids_file:
        args.ids = {line.strip() for line in Path(args.ids_file).read_text(encoding="utf-8").splitlines()
                    if line.strip()}
    ir = load_ir(args.ir)
    pattern = re.compile(args.grep, re.I) if args.grep else None
    previous = {}
    for before, q in zip([None] + ir["questions"][:-1], ir["questions"]):
        previous[q["id"]] = before if before and before["rawmd"] == q["rawmd"] else None
    hits = [q for q in ir["questions"] if matches(q, args, pattern)]
    if args.json:
        print(json.dumps(hits, ensure_ascii=False, indent=1))
        return
    for q in hits:
        if args.brief:
            print(f"{q['id']}\t{q['year']}\t{q['round_raw']}\t{q['type']}\t{q['source_no']}\t{q['stem'][:70]}")
        else:
            show(q, args.hidden, args.show_images, previous[q["id"]])
    print(f"# {len(hits)} question(s)", file=sys.stderr)


if __name__ == "__main__":
    main()
