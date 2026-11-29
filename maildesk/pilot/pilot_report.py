"""파일럿 결과 보고서: 평소 방식(기준 기간) vs Maildesk 사용 처리 시간 비교

입력: pilot_data/timing.jsonl  (검토 화면·기준 기간 화면이 자동으로 쌓은 기록)
출력: pilot_data/report.md     (숫자만 — 메일 내용은 넣지 않음)

사용법: python maildesk/pilot/pilot_report.py
"""
import json
import os
import statistics
from collections import defaultdict
from datetime import datetime
from pathlib import Path

PD = Path(os.environ.get("MAILDESK_PILOT_DIR") or Path(__file__).resolve().parent.parent.parent / "pilot_data")


def load():
    recs = []
    try:
        for line in (PD / "timing.jsonl").read_text(encoding="utf-8").splitlines():
            if line.strip():
                recs.append(json.loads(line))
    except FileNotFoundError:
        pass
    # Maildesk: 같은 메일을 '완료 취소' 후 다시 완료하면 마지막 기록만 센다
    last = {}
    base = []
    edits = defaultdict(int)
    for r in recs:
        if r.get("mode") == "baseline" and r.get("type") == "done":
            base.append(r)
        elif r.get("mode") == "maildesk":
            if r.get("type") == "done":
                last[r["id"]] = r
            elif r.get("type") == "undone":
                last.pop(r["id"], None)
    return base, list(last.values())


def stats(rows):
    s = [r["seconds"] for r in rows if r.get("seconds", 0) > 0]
    if not s:
        return None
    return {"n": len(s), "mean": statistics.mean(s), "median": statistics.median(s),
            "first": min(r["at"] for r in rows)[:10], "last": max(r["at"] for r in rows)[:10]}


def fmt(sec):
    sec = round(sec)
    return f"{sec // 60}분 {sec % 60}초" if sec >= 60 else f"{sec}초"


def main():
    base, md = load()
    b, m = stats(base), stats(md)
    L = [f"# Maildesk 파일럿 결과 ({datetime.now():%Y-%m-%d %H:%M} 기준)", ""]
    L += ["| 구분 | 기간 | 메일 수 | 1건 평균 | 1건 중앙값 |", "|---|---|---|---|---|"]
    for name, s in (("평소 방식", b), ("Maildesk 사용", m)):
        L.append(f"| {name} | {s['first']} ~ {s['last']} | {s['n']}건 | {fmt(s['mean'])} | {fmt(s['median'])} |"
                 if s else f"| {name} | - | 0건 | - | - |")
    if b and m:
        L += ["", f"- 평균 기준 처리 시간 변화: **{(1 - m['mean'] / b['mean']) * 100:.0f}% 단축**"
                  f" ({fmt(b['mean'])} → {fmt(m['mean'])})",
              f"- 중앙값 기준: {(1 - m['median'] / b['median']) * 100:.0f}% 단축 ({fmt(b['median'])} → {fmt(m['median'])})"]
    else:
        L += ["", "- 두 기간의 기록이 모두 있어야 비교할 수 있습니다."]
    if md:
        edited = sum(1 for r in md if r.get("edited_fields", 0) > 0)
        draft_edited = sum(1 for r in md if r.get("draft_edited"))
        L += [f"- Maildesk 사용 중 AI 분류를 고친 메일: {edited}/{len(md)}건 ({edited / len(md) * 100:.0f}%)",
              f"- 회신 초안을 고친 메일: {draft_edited}건"]
    by = defaultdict(lambda: {"baseline": [], "maildesk": []})
    for r in base:
        by[r.get("cat2", "-")]["baseline"].append(r["seconds"])
    for r in md:
        by[r.get("cat2", "-")]["maildesk"].append(r["seconds"])
    L += ["", "## 유형별", "", "| 유형 | 평소 (건, 평균) | Maildesk (건, 평균) |", "|---|---|---|"]
    for cat, v in sorted(by.items()):
        f = lambda xs: f"{len(xs)}건, {fmt(statistics.mean(xs))}" if xs else "-"  # noqa: E731
        L.append(f"| {cat} | {f(v['baseline'])} | {f(v['maildesk'])} |")
    L += ["", "## 주의", "",
          "- 측정자 = 사용자 본인 1명. 같은 사람이 시간을 재므로 기대 효과가 섞일 수 있음.",
          "- 두 기간의 메일 종류·난이도가 다를 수 있음 → 유형별 표를 함께 볼 것.",
          "- 포트폴리오에는 기간, 메일 수, 측정 방법을 숫자와 함께 적는다."]
    (PD / "report.md").write_text("\n".join(L) + "\n", encoding="utf-8")
    print("\n".join(L))


if __name__ == "__main__":
    main()
