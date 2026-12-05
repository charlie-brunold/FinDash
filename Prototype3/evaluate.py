"""Score the assistant on test_questions.csv.

Usage:  python evaluate.py            (waits between questions to stay under Groq's free-tier limits)
        python evaluate.py --delay 0

For each question it checks:
  answer correct   every required phrase appears in the answer (a|b means either phrase counts)
  citations        share of the expected cells the answer cites (citation recall)
  invalid cites    cited cells that were not in the evidence the model was given
  verified         the answer passed the citation and number checks with no warnings
"""
import argparse
import csv
import time

import assistant as fa

HERE = fa.HERE


def contains_all(answer: str, groups: str) -> bool:
    text = answer.lower().replace("$", "")
    return all(any(option.strip().lower() in text for option in group.split("|"))
               for group in groups.split(";") if group.strip())


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--delay", type=float, default=12, help="seconds between LLM questions")
    args = parser.parse_args()

    bot = fa.Assistant()
    print(f"Model: {bot.model if bot.llm_ready else 'none (no GROQ_API_KEY)'} · search: {bot.search.method}\n")
    rows = list(csv.DictReader(open(HERE / "test_questions.csv")))
    results = []

    for i, row in enumerate(rows, 1):
        result = bot.ask(row["question"])
        expected_cites = [c for c in row["must_cite"].split(";") if c]
        cited_from_answer = set(result.cited) | set(fa.extract_citations(result.answer))
        recall = (sum(c in cited_from_answer for c in expected_cites) / len(expected_cites)) if expected_cites else 1.0
        invalid = sum("not in the evidence: " in w and "Cited" in w for w in result.warnings)
        correct = contains_all(result.answer, row["must_contain"])
        results.append({
            "question": row["question"], "expect": row["expect"], "type": result.parsed.qtype,
            "correct": correct, "citation_recall": round(recall, 2), "invalid_cites": invalid,
            "verified": not result.warnings, "used_llm": result.used_llm, "seconds": round(result.seconds, 1),
            "tokens": result.tokens, "answer": result.answer.replace("\n", " "),
        })
        mark = "PASS" if correct and recall == 1 else "FAIL"
        print(f"[{i:2}/{len(rows)}] {mark}  cites {recall:.0%}  {result.seconds:4.1f}s  {row['question']}")
        if mark == "FAIL":
            print(f"        answer: {result.answer[:300]}")
        for w in result.warnings:
            print(f"        warning: {w}")
        if result.used_llm and i < len(rows):
            time.sleep(args.delay)

    n = len(results)
    answered = [r for r in results if r["expect"] in ("answer", "missing")]
    declined = [r for r in results if r["expect"] == "decline"]
    llm = [r for r in results if r["used_llm"]]
    print("\nSummary")
    print(f"  Answer correct:          {sum(r['correct'] for r in answered)}/{len(answered)}")
    print(f"  Correctly declined:      {sum(r['correct'] for r in declined)}/{len(declined)}")
    print(f"  Citation recall (avg):   {sum(r['citation_recall'] for r in answered) / max(len(answered), 1):.0%}")
    print(f"  Answers with bad cites:  {sum(r['invalid_cites'] > 0 for r in results)}/{n}")
    print(f"  Passed verification:     {sum(r['verified'] for r in results)}/{n}")
    print(f"  Avg time per question:   {sum(r['seconds'] for r in results) / n:.1f}s")
    if llm:
        print(f"  Avg tokens per LLM call: {sum(r['tokens'] for r in llm) / len(llm):.0f}")

    out = HERE / "eval_results.csv"
    with out.open("w", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=list(results[0].keys()))
        writer.writeheader()
        writer.writerows(results)
    print(f"\nSaved {out.name}")


if __name__ == "__main__":
    main()
