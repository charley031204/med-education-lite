"""Build the compact review packet for the LLM merge review (references/MERGE.md §3).

The packet holds only what the review needs: per group the ids, year labels, the stems
(160 characters each when they differ), the pair similarities, choice-set differences,
differing body/transcription lines, hidden maker memos, image names and whether the image
SHA-256 values match. It never holds whole questions. The review agent writes the decisions.
Use --ids (the selected chapter list) by default: it limits the packet to the groups and
suggestions of that list and adds the final-list checks.

    python merge_questions.py packet --ir ir.json --merges merges.json --images "<image folder>"
        --out packet.md --ids ids.txt [--risk-only]

--risk-only shortens groups with the script hint "merge" and without a risk signal
(previous-block case, in-image transcription differences, choice order change) to one line each. Those groups
still need an LLM decision line. Other groups and suggestions are always shown in full.
"""
import argparse
import json
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from merge_questions import BODY_KINDS, carried_case, choices, norm, previous_map  # noqa: E402
from yama_ir import index_ir, load_ir, printable_lines, sort_members  # noqa: E402

STEM_END_RE = re.compile(r"(?:\?|？|[.。]|시오|은|는|가|을|를|것|오|다|\))\s*$")


def short(text, limit=160):
    text = re.sub(r"\s+", " ", text or "").strip()
    return text if len(text) <= limit else text[:limit - 1] + "…"


def label(q):
    return f"{q['id']} [{q['year']} {q['round_raw'] or '-'} {q['source_no'] or '?'}번]"


def choice_lines(q):
    return [line["text"] for line in printable_lines(q) if line["kind"] == "choice"]


def body_lines(q):
    return [line.get("text", "") for line in printable_lines(q) if line["kind"] in BODY_KINDS]


def risk(group, by_id):
    members = [by_id[qid] for qid in group["members"]]
    signals = list(group.get("flags", []))
    if "transcription" in group.get("basis", ""):
        signals.append("transcription_diff")
    if group.get("kind") == "choice_order":
        signals.append("choice_order")
    if group.get("kind") == "variant" or "text differs" in group.get("basis", ""):
        signals.append("text_variant")
    return signals


def group_block(group, by_id):
    members = sort_members([by_id[qid] for qid in group["members"]])
    out = [f"### {group['group']} · {group['decision']} · hint {group.get('hint', '-')} · "
           f"{group.get('reason') or group.get('basis')}"]
    signals = risk(group, by_id)
    if signals:
        out.append(f"- signals: {', '.join(signals)}")
    out.append("- members: " + " · ".join(label(q) for q in members))
    stems = {short(q["stem"], 80) for q in members}
    if len(stems) == 1:
        out.append("- stem: " + stems.pop())
    else:
        out += [f"- stem {q['id']}: {short(q['stem'], 160)}" for q in members]
    for pair in group.get("pairs", []):
        overlap = pair.get("choice_overlap")
        out.append(f"- pair {' ~ '.join(pair['members'])}: stem {pair['stem_similarity']} · text "
                   f"{pair['text_similarity']}" + (f" · choices {overlap}" if overlap is not None else ""))
    sets = [set(choice_lines(q)) for q in members]
    if sets and any(sets):
        common = set.intersection(*sets)
        diff = [f"{label(q).split(' ')[0]}: " + " / ".join(short(c, 80) for c in sorted(s - common))
                for q, s in zip(members, sets) if s - common]
        out.append("- choices: " + (f"{len(common)} same" if not diff else "raw text differs → " + " || ".join(diff)))
    bodies = [body_lines(q) for q in members]
    if len({tuple(norm(x) for x in b) for b in bodies}) > 1:
        common = set.intersection(*[set(b) for b in bodies])
        for q, lines in zip(members, bodies):
            extra = [short(x) for x in lines if x not in common]
            if extra:
                out.append(f"- body {q['id']}: " + " / ".join(extra[:4]))
    for q in members:
        memos = [short(line.get("text", ""), 80) for line in q["lines"] if line["kind"] == "memo"]
        if memos:
            out.append(f"- hidden memo {q['id']} (not printed): " + " / ".join(memos[:3]))
    if group.get("images"):
        shas = {tuple(sorted(i["sha256"] or "missing" for i in group["images"][q["id"]])) for q in members}
        names = " | ".join(f"{q['id']}: " + (",".join(i["file"] for i in group["images"][q["id"]]) or "(none)")
                           for q in members)
        out.append(f"- images: sha {'same' if len(shas) == 1 else 'differ'} · {names}")
    return out


def final_checks(selected, ir, groups):
    by_id = index_ir(ir)
    previous = previous_map(ir)
    out = []
    grouped = {}
    for group in groups:
        for qid in group["members"]:
            grouped.setdefault(qid, set()).update(group["members"])
    seen = {}
    for qid in selected:
        q = by_id.get(qid)
        if q is None:
            continue
        key = norm(q["stem"])
        other = seen.get(key)
        if other and other not in grouped.get(qid, set()):
            out.append(f"- duplicate stem not grouped: {label(by_id[other])} ~ {label(q)}")
        seen.setdefault(key, qid)
        stem = q["stem"].strip()
        if len(norm(stem)) < 6 or not STEM_END_RE.search(stem):
            out.append(f"- stem short or cut: {label(q)} \"{short(stem, 80)}\"")
        count = len(choices(q))
        if q["type"].upper().startswith("MCQ") and count not in (4, 5):
            out.append(f"- choice count {count}: {label(q)}")
        carried = carried_case(previous.get(qid))
        if carried:
            out.append(f"- shared case may sit in the previous block: {label(q)} ~ \"{short(carried[-1], 80)}\"")
    return out


def main(argv=None):
    parser = argparse.ArgumentParser(description="LLM merge review packet")
    parser.add_argument("--ir", required=True)
    parser.add_argument("--merges", required=True)
    parser.add_argument("--images")
    parser.add_argument("--out", required=True)
    parser.add_argument("--ids")
    parser.add_argument("--risk-only", action="store_true")
    args = parser.parse_args(argv)
    ir = load_ir(args.ir)
    by_id = index_ir(ir)
    merges = json.loads(Path(args.merges).read_text(encoding="utf-8"))
    selected = None
    if args.ids:
        selected = [line.strip() for line in Path(args.ids).read_text(encoding="utf-8").splitlines() if line.strip()]
    groups = merges["groups"]
    if selected is not None:
        wanted = set(selected)
        groups = [g for g in groups if wanted & set(g["members"])]
    lines = ["# merge review packet", "",
             "Write per group: decision (merge or separate; no other value), reason (one line), reviewed_by: llm.",
             "Rules: references/MERGE.md §3. Same question = same asked content and the same choice set.",
             "Case, spacing, punctuation, choice marks, choice order and a one-character particle or",
             "ending difference do not make a different question. Meaning symbols, numbers, units,",
             "negation, case age or sex, and figure marks that point elsewhere make a different question.",
             "A group can hold more than one question: set it 'separate' and append a sub-group",
             "{members, decision: merge, reason, reviewed_by: llm, source: llm} for the same members.",
             "If the images differ, open them. If unsure, do not merge.", ""]
    sent = 0
    short_list = []
    for group in groups:
        if args.risk_only and group.get("hint", group["decision"]) == "merge" and not risk(group, by_id):
            short_list.append(f"- {group['group']} · merge · {group.get('reason') or group.get('basis')} · "
                              + " · ".join(label(by_id[qid]) for qid in group["members"]))
            continue
        lines += group_block(group, by_id) + [""]
        sent += 1
    if short_list:
        lines += ["## low-risk script merges (decision line still needed)"] + short_list + [""]
    suggestions = merges.get("suggestions", [])
    if selected is not None:
        suggestions = [s for s in suggestions if set(selected) & set(s["members"])]
    if suggestions:
        lines.append("## suggestions (same choices, similar stem)")
        for item in suggestions:
            a, b = (by_id[qid] for qid in item["members"])
            lines.append(f"- {label(a)} ~ {label(b)} · sim {item['stem_similarity']} · "
                         f"\"{short(a['stem'], 80)}\" | \"{short(b['stem'], 80)}\"")
        lines.append("")
    if selected is not None:
        checks = final_checks(selected, ir, merges["groups"])
        lines.append("## final-list checks")
        lines += checks or ["- none"]
    text = "\n".join(lines) + "\n"
    Path(args.out).write_text(text, encoding="utf-8")
    print(json.dumps({"groups_in_full": sent, "groups_one_line": len(short_list), "groups_total": len(groups),
                      "suggestions": len(suggestions),
                      "lines": text.count("\n"), "chars": len(text)}, ensure_ascii=False))


if __name__ == "__main__":
    main()
