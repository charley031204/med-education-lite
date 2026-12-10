"""Collect merge candidates for the LLM merge review, and build the LLM review packet.

The script collects candidates. It does not decide. Every group starts with
"decision": "pending". The LLM review (references/MERGE.md §3 and PROCEDURE.md §5, a separate review agent) writes
"merge" or "separate", a one-line "reason" and "reviewed_by": "llm" for every group.
validate.py blocks a plan whose groups still have "pending" or "ask_user", an empty reason,
or no LLM review. The script fields "hint" and "basis" are only a reading aid.

Candidates are collected loosely, so that the script cannot drop a same-question pair:
- Text is compared after NFKC and casefold, with tags, choice marks, spaces, punctuation and
  symbols removed. So case, spacing, punctuation and choice order never split a pair.
  Meaning symbols (≤ ≥ ↑ ↓ → ← + − ±) and negation words are removed only for this test;
  a difference in them is flagged ("meaning_symbol_differs", "negation_differs") for the review.
- The compared stem is the stem line plus the body text lines before the first choice or image.
- Choice lines are kind "choice" lines and text lines that start with a choice mark ("- 1)").
- Similarity is the Dice coefficient of character bigrams. A one-character difference
  (a particle or an ending) keeps the similarity high.
- The thresholds are wide. A pair is a candidate when both questions have the same normalized
  choice set (two or more choices, not only combination choices such as "가, 나"; any choice
  length, any order) and the stem similarity is at least SAME_SET_STEM. Otherwise the
  whole-text similarity must be at least FULL_MIN and:
  both questions have two or more informative choices (three or more characters) and
  CHOICE_ALONE of the choices match (a choice matches when its similarity is at least
  CHOICE_MATCH), or CHOICE_WITH_STEM of the choices match and the stem similarity is at least
  STEM_WITH_CHOICE; otherwise the whole-text similarity is at least TEXT_ALONE, or the stem
  similarity is at least STEM_ALONE, or CHOICE_ALONE of the choices match and the stem
  similarity is at least SAME_SET_STEM (short choices with one different choice).
- A pair with the strict key of earlier versions (the same normalized stem and the same
  sorted choice set; for a question without choices the same stem and body) is always a
  candidate (strict_pairs). The loose test only adds pairs to this set.
Pairs are joined into groups (connected components). A group can hold questions that are
not all one question. Then the LLM sets the group to "separate" and appends a sub-group with
"source": "llm" for the members that are one question.

Script hints (not decisions):
- "merge": no images, or the same image SHA-256 multiset, and the same text.
- "separate": images only in some members, or all members come from one exam.
- "pending": anything else (different text, different images, a set question, members of
  one exam next to other exams).

Usage:
    python merge_questions.py --ir ir.json --images "<image folder>" --out merges.json
        [--ids ids.txt]   # pairs need one selected id; the partner can be any IR question
        [--previous merges.json]   # keep LLM decisions for the same members and LLM-added groups
    python merge_questions.py packet --ir ir.json --merges merges.json --images "<image folder>"
        --out packet.md [--ids ids.txt] [--risk-only]
"""
import argparse
import collections
import hashlib
import json
import re
import sys
import unicodedata
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from yama_ir import choice_order_differs, load_ir, printable_lines, sort_members  # noqa: E402

SCHEMA = "yama-merge/1"


KEEP_SYMBOLS = "≤≥↑↓→←+−±"
TRANSCRIPT_RE = re.compile(r"^(?:\[?판독 불가|(?:그림|영상|사진|도표|화면)\s*(?:에서\s*읽히는\s*)?(?:라벨|표기|표시|표식|측정값))")

# Loose candidate test (see the module text). Changing a value can only change how many
# candidates the LLM reads; the LLM still decides every group.
FULL_MIN = 0.35
CHOICE_MATCH = 0.6
CHOICE_ALONE = 0.8
CHOICE_WITH_STEM = 0.5
STEM_WITH_CHOICE = 0.6
TEXT_ALONE = 0.7
STEM_ALONE = 0.8
SAME_SET_STEM = 0.5
CHOICE_MARK_RE = re.compile(r"^\s*[-*]?\s*(?:\d{1,2}\s*[).]|[①-⑩])\s*")
COMBINATION_RE = re.compile(r"^[가나다라마바사아ㄱ-ㅎ0-9]*$")
NEGATION_RE = re.compile(r"않|아닌|아니|없는|틀린|옳지|잘못|부적절|거리가\s*먼|제외")


def norm(text):
    text = unicodedata.normalize("NFKC", text or "").lower()
    text = re.sub(r"<[^>]+>", "", text)
    return re.sub(rf"[\s_]+|[^\w{KEEP_SYMBOLS}]+", "", text)


def choices(q):
    return [norm(re.sub(r"^\s*(?:\d{1,2}\)|[①-⑩])\s*", "", line["text"]))
            for line in printable_lines(q) if line["kind"] == "choice"]


BODY_KINDS = ("text", "subq", "table_row", "note")


def transcript_lines(q):
    """Indexes of lines that only transcribe text inside an image: a labelled line
    ("그림 표기: ...") or the first short non-sentence line right after an image."""
    result = set()
    after_image = False
    for index, line in enumerate(printable_lines(q)):
        text = line.get("text", "").strip()
        if line["kind"] == "image":
            after_image = True
            continue
        if line["kind"] in BODY_KINDS and (TRANSCRIPT_RE.match(text) or (
                after_image and len(text) <= 150 and not re.search(r"(?:다|요|까)[.?]?$", text))):
            result.add(index)
        after_image = False
    return result


def body_text(q, skip_transcripts=False):
    skip = transcript_lines(q) if skip_transcripts else set()
    return norm(" ".join(line.get("text", "") for index, line in enumerate(printable_lines(q))
                         if line["kind"] in BODY_KINDS and index not in skip))


def generic_stem(q):
    stem = norm(q["stem"])
    return len(stem) <= 30 or bool(re.search(r"\d+번|위환자|이환자|다음증례|위증례", stem))


CARRY_NOISE_RE = re.compile(r"^(?:원문 표시|인쇄 답안|학번|\[?판독 불가|\[?원문 결락|\d{4}년도|시험일|출제자)")
CARRY_CASE_RE = re.compile(r"(?:다|시오)[.。]?\s*$|증례|답하시오|문제|\(\s*\d+\s*[-~,]\s*\d+")


def carried_case(previous_question):
    """Hidden lines after the last choice of the previous question that read like the
    shared case of a question set (not answer marks, page titles or image labels)."""
    if previous_question is None:
        return []
    return [line["text"] for line in previous_question["lines"]
            if line.get("trailing") and len(line.get("text", "")) >= 15
            and not CARRY_NOISE_RE.match(line["text"]) and CARRY_CASE_RE.search(line["text"])]


def image_files(q):
    return [image["file"] for line in printable_lines(q) if line["kind"] == "image" for image in line["images"]]


def file_sha(root, name, cache={}):
    path = Path(root) / name
    if path not in cache:
        cache[path] = hashlib.sha256(path.read_bytes()).hexdigest() if path.is_file() else None
    return cache[path]


# ---------------------------------------------------------------- loose candidate test
def loose(text):
    """NFKC, casefold, no tags, no spaces, no punctuation, no symbols."""
    text = unicodedata.normalize("NFKC", text or "").casefold()
    return re.sub(r"[\W_]+", "", re.sub(r"<[^>]+>", "", text))


def is_choice_line(line):
    return line["kind"] == "choice" or (line["kind"] in BODY_KINDS and bool(CHOICE_MARK_RE.match(line.get("text", ""))))


def loose_choices(q):
    found = [loose(CHOICE_MARK_RE.sub("", line.get("text", ""), count=1))
             for line in printable_lines(q) if is_choice_line(line)]
    return [text for text in found if text]


def lead_text(q):
    """The stem and the body text lines before the first choice or image."""
    parts = [q.get("stem", "")]
    for line in printable_lines(q):
        if line["kind"] == "image" or is_choice_line(line):
            break
        if line["kind"] in BODY_KINDS:
            parts.append(line.get("text", ""))
    return " ".join(parts)


def full_text(q):
    return " ".join([q.get("stem", "")] + [line.get("text", "") for line in printable_lines(q)
                                           if line["kind"] in BODY_KINDS + ("choice",)])


def bigrams(text):
    return {text[i:i + 2] for i in range(len(text) - 1)} or ({text} if text else set())


def dice(a, b):
    if not a or not b:
        return 1.0 if a == b else 0.0
    return 2 * len(a & b) / (len(a) + len(b))


def profile(q):
    opts = loose_choices(q)
    lead = lead_text(q)
    return {"id": q["id"], "lead": bigrams(loose(lead)), "full": bigrams(loose(full_text(q))),
            "choices": [(text, bigrams(text)) for text in opts],
            "choice_texts": frozenset(opts),
            "content_choices": len(opts) >= 2 and not all(COMBINATION_RE.match(text) for text in opts),
            "informative": sum(len(text) >= 3 and not COMBINATION_RE.match(text) for text in opts),
            "symbols": frozenset(ch for ch in unicodedata.normalize("NFKC", full_text(q)) if ch in KEEP_SYMBOLS),
            "negation": frozenset(NEGATION_RE.findall(unicodedata.normalize("NFKC", lead)))}


def choice_overlap(a, b):
    if not a or not b:
        return 0.0
    matched = sum(1 for text, grams in a if any(text == other or dice(grams, other_grams) >= CHOICE_MATCH
                                                 for other, other_grams in b))
    return matched / max(len(a), len(b))


def candidate(pa, pb):
    """Return the similarity record of a loose candidate pair, or None."""
    if not pa["full"] or not pb["full"]:
        return None
    full = dice(pa["full"], pb["full"])
    content = pa["content_choices"] and pb["content_choices"]
    same_set = content and pa["choice_texts"] == pb["choice_texts"]
    if full < FULL_MIN and not same_set:
        return None
    stem = dice(pa["lead"], pb["lead"])
    record = {"members": [pa["id"], pb["id"]], "stem_similarity": round(stem, 3), "text_similarity": round(full, 3)}
    # The same choice set (any choice length, any order) with a related stem is always a candidate.
    if same_set and stem >= SAME_SET_STEM:
        record["choice_overlap"] = 1.0
        return record
    if full < FULL_MIN:
        return None
    if content:
        overlap = choice_overlap(pa["choices"], pb["choices"])
        record["choice_overlap"] = round(overlap, 3)
    if pa["informative"] >= 2 and pb["informative"] >= 2:
        ok = overlap >= CHOICE_ALONE or (overlap >= CHOICE_WITH_STEM and stem >= STEM_WITH_CHOICE)
    else:
        # Short choices (one or two characters, abbreviations): one differing choice still counts.
        ok = full >= TEXT_ALONE or stem >= STEM_ALONE or (
            content and overlap >= CHOICE_ALONE and stem >= SAME_SET_STEM)
    return record if ok else None


def strict_key(q):
    """The merge key of earlier versions: same normalized stem and sorted choice set."""
    opts = choices(q)
    stem = norm(q["stem"])
    if not stem:
        return None
    return ("choice", stem, tuple(sorted(opts))) if len(opts) >= 2 else ("text", stem, body_text(q))


def strict_pairs(questions):
    buckets = collections.defaultdict(list)
    for q in questions:
        key = strict_key(q)
        if key is not None:
            buckets[key].append(q["id"])
    return {tuple(sorted((a, b))) for ids in buckets.values() for i, a in enumerate(ids) for b in ids[i + 1:]}


def candidate_pairs(questions, selected=None):
    """All loose candidate pairs. With `selected`, a pair needs one selected id.
    Returns {(id_a, id_b): record}. Every strict pair is included."""
    profiles = {q["id"]: profile(q) for q in questions}
    ids = [q["id"] for q in questions]
    wanted = set(ids) if selected is None else set(selected) & set(ids)
    pairs = {}
    for i, a in enumerate(ids):
        for b in ids[i + 1:]:
            if a not in wanted and b not in wanted:
                continue
            record = candidate(profiles[a], profiles[b])
            if record:
                pairs[tuple(sorted((a, b)))] = record
    for key in strict_pairs(questions):
        if key[0] in wanted or key[1] in wanted:
            pairs.setdefault(key, {"members": list(key), "stem_similarity": 1.0, "text_similarity": 1.0})
    return pairs, profiles


def components(pairs):
    parent = {}

    def find(x):
        parent.setdefault(x, x)
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x

    for a, b in pairs:
        parent[find(a)] = find(b)
    grouped = collections.defaultdict(set)
    for x in list(parent):
        grouped[find(x)].add(x)
    return [members for members in grouped.values() if len(members) >= 2]


def script_hint(members, image_root, previous):
    """Hint, basis and flags of one group (a reading aid, not a decision)."""
    images = {q["id"]: [{"file": name, "sha256": file_sha(image_root, name)} for name in image_files(q)]
              for q in members}
    shas = {tuple(sorted(item["sha256"] or "missing" for item in images[q["id"]])) for q in members}
    has_images = any(images.values())
    bodies = {body_text(q) for q in members}
    core_bodies = {body_text(q, skip_transcripts=True) for q in members}
    exams = [(q["source"], q["year"], tuple(q["heading_path"][-1:])) for q in members]
    same_sha = len(shas) == 1 and "missing" not in next(iter(shas))
    carried = [q["id"] for q in members if carried_case(previous.get(q["id"]))]
    flags = []
    if len(set(exams)) < len(exams):
        same_no = len({(e, q["source_no"]) for e, q in zip(exams, members)}) < len(members)
        if same_no:
            flags.append("possible_duplicate")
        if len(set(exams)) == 1:
            hint = "separate"
            basis = ("same exam, same number: possible duplicate transcription; both printed until the "
                     "source is checked" if same_no else "same exam, different questions")
        else:
            flags.append("same_exam_members")
            hint, basis = "pending", "two or more members from one exam, others from other exams: split by hand"
    elif has_images and not all(images.values()):
        hint, basis = "separate", "image only in some members: separate unless a PDF check shows one question"
    elif len(bodies) > 1 and not (has_images and same_sha and len(core_bodies) == 1):
        hint, basis = "pending", "different case text: read both"
    elif carried and generic_stem(members[0]):
        hint, basis = "pending", "generic stem; the case may sit in the previous block (set question)"
    elif not has_images:
        hint, basis = "merge", "same text, no image"
    elif same_sha:
        hint = "merge"
        basis = ("same image SHA-256; only in-image transcription lines differ" if len(bodies) > 1
                 else "same text, same image SHA-256")
    else:
        hint, basis = "pending", "different images: compare the pictures"
    if carried:
        flags.append("previous_block_case")
    return hint, basis, flags, (images if has_images else {})


def find_groups(questions, image_root, previous=None, selected=None, all_questions=None):
    """Loose candidate groups. questions: the questions to compare (all IR questions);
    selected: ids that a pair must touch (None = all); previous: {id: previous question}."""
    previous = previous or {}
    pairs, profiles = candidate_pairs(questions, selected)
    by_id = {q["id"]: q for q in questions}
    groups = []
    for member_ids in components(pairs):
        members = sort_members([by_id[qid] for qid in member_ids])
        hint, basis, flags, images = script_hint(members, image_root, previous)
        differences = []
        if len({loose(lead_text(q)) for q in members}) > 1:
            differences.append("stem text differs")
        loose_sets = {tuple(sorted(loose_choices(q))) for q in members}
        if len(loose_sets) > 1:
            differences.append("choice text differs")
        if len({profiles[q["id"]]["symbols"] for q in members}) > 1:
            flags.append("meaning_symbol_differs")
        if len({profiles[q["id"]]["negation"] for q in members}) > 1:
            flags.append("negation_differs")
        if selected is not None and any(q["id"] not in selected for q in members):
            flags.append("unselected_member")
        if differences and hint == "merge":
            hint = "pending"
        # "choice_order": a member prints the paired choices in another order than the latest
        # member (the builder and validate use the same rule for the notice).
        kind = "choice_order" if choice_order_differs(members) else (
            "identical" if not differences else "variant")
        groups.append({"members": [q["id"] for q in members], "kind": kind,
                       "choice_count": len(loose_choices(members[0])),
                       "years": [q["year"] for q in members], "images": images,
                       "decision": "pending", "reason": "", "reviewed_by": "script",
                       "hint": hint, "basis": "; ".join(differences + [basis]), "flags": flags,
                       "pairs": sorted((record for key, record in pairs.items() if key[0] in member_ids),
                                       key=lambda r: r["members"]),
                       "image_review": ""})
    groups.sort(key=lambda g: g["members"][0])
    for number, group in enumerate(groups, 1):
        group["group"] = f"g{number:03d}"
    return groups


def previous_map(ir):
    questions = ir["questions"]
    return {b["id"]: a for a, b in zip(questions, questions[1:]) if a["rawmd"] == b["rawmd"]}


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")  # Korean JSON on cp949 consoles
    if len(sys.argv) > 1 and sys.argv[1] == "packet":
        from merge_packet import main as packet_main
        return packet_main(sys.argv[2:])
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    parser.add_argument("--ir", required=True)
    parser.add_argument("--images", required=True)
    parser.add_argument("--ids")
    parser.add_argument("--previous")
    parser.add_argument("--out", required=True)
    args = parser.parse_args()
    ir = load_ir(args.ir)
    selected = None
    if args.ids:
        selected = {line.strip() for line in Path(args.ids).read_text(encoding="utf-8").splitlines() if line.strip()}
    groups = find_groups(ir["questions"], args.images, previous_map(ir), selected)
    if args.previous:
        old = {tuple(g["members"]): g for g in json.loads(Path(args.previous).read_text(encoding="utf-8"))["groups"]}
        for group in groups:
            prior = old.get(tuple(group["members"]))
            if prior and prior.get("reviewed_by") == "llm":
                for key in ("decision", "reason", "reviewed_by", "image_review"):
                    group[key] = prior.get(key, group[key])
        current = {tuple(g["members"]) for g in groups}
        groups += [g for members, g in old.items() if members not in current and g.get("source") == "llm"]
    data = {"schema": SCHEMA, "ir_sha256": hashlib.sha256(Path(args.ir).read_bytes()).hexdigest(),
            "scope": "pairs touching selected ids" if args.ids else "all questions",
            "groups": groups, "suggestions": []}
    Path(args.out).write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")
    counts = {"groups": len(groups),
              "pairs": sum(len(g.get("pairs", [])) for g in groups),
              "choice_order_groups": sum(g.get("kind") == "choice_order" for g in groups),
              "variant_groups": sum(g.get("kind") == "variant" for g in groups),
              "decisions": dict(collections.Counter(g["decision"] for g in groups)),
              "hints": dict(collections.Counter(g.get("hint", "-") for g in groups)),
              "grouped_questions": sum(len(g["members"]) for g in groups),
              "groups_with_unselected_member": sum("unselected_member" in g.get("flags", []) for g in groups)}
    print(json.dumps(counts, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
