"""Maildesk v2 분류 정확도 — GPT가 쓴 시험 메일 20건(정답 = GPT의 writer_note)을 Claude 엔진 분류기로 채점

- 문제(메일·정답)는 GPT, 분류는 Claude → 예전 30건(전부 Claude)보다 독립적인 시험.
- 정답은 GPT가 적은 '의도'이며 사람 검토 전이다(보고서에 명시).
- Outlook 없이 실행. 엔진과 같은 경로: 인용 제거 → 개인정보 가리기 → ai_v2.classify.

사용법: python maildesk/eval_v2.py
결과: maildesk/results/v2_gpt20_predictions.json, v2_gpt20_report.md
"""
import json
import re
import sys
import tempfile
import time
from datetime import datetime
from pathlib import Path

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT / "engine"))
sys.path.insert(0, str(ROOT / "pilot"))
sys.path.insert(0, str(ROOT / "connect"))
import ai_v2  # noqa: E402
import engine  # noqa: E402

RECEIVED = "2026-12-01T09:00"  # 시험 기준: 모든 메일을 12/1(화) 오전에 받았다고 가정
REF = "2026-12-01T10:00 (Tue)"


def expected(note):
    cat = note["intended_cat"]
    if cat in ai_v2.CAT1 and cat != "일반":
        return {"cat1": cat, "cat2": "-"}
    return {"cat1": "일반", "cat2": cat}


def expected_due(note):
    m = re.search(r"(\d{1,2})월\s*(\d{1,2})일", note.get("due") or "")
    return f"2026-{int(m[1]):02d}-{int(m[2]):02d}" if m else None


def main():
    mails = json.loads((ROOT / "data" / "gpt_testmails_v1.json").read_text(encoding="utf-8"))["mails"]
    exe = ai_v2.cli.find_claude()
    wd = tempfile.mkdtemp(prefix="md-eval2-")
    rows, preds = [], {}
    for m in mails:
        mail = {"received_at": RECEIVED, "received_ts": RECEIVED, "from_name": "", "company": "",
                "subject": m["subject"], "body": m["body"], "conversation_id": ""}
        masked, _, _ = engine.masked_copy(mail, [])
        t0 = time.time()
        p, _ = ai_v2.classify(exe, wd, masked, REF)
        sec = round(time.time() - t0, 1)
        exp = expected(m["writer_note"])
        preds[m["no"]] = {**p, "seconds": sec}
        rows.append((m, exp, p, sec))
        print(f"  {m['no']:2} {sec:5}초  정답 {exp['cat1']}/{exp['cat2']} · 예측 {p.get('cat1')}/{p.get('cat2')}", flush=True)

    def acc(fn):
        ok = [fn(m, e, p) for m, e, p, _ in rows]
        ok = [x for x in ok if x is not None]
        return sum(ok), len(ok)

    metrics = {
        "1차 분류": acc(lambda m, e, p: p.get("cat1") == e["cat1"]),
        "2차 분류(업무 유형)": acc(lambda m, e, p: p.get("cat2") == e["cat2"]),
        "회신 필요": acc(lambda m, e, p: p.get("reply_needed") == m["writer_note"]["reply_needed"]),
        "행동 필요": acc(lambda m, e, p: p.get("action_needed") == m["writer_note"]["action_needed"]),
        "기한 날짜(날짜가 적힌 메일만)": acc(lambda m, e, p: None if not expected_due(m["writer_note"])
                                     else p.get("due_date") == expected_due(m["writer_note"])),
    }
    need = [(m, p) for m, e, p, _ in rows if m["writer_note"]["reply_needed"] == "예"]
    act = [(m, p) for m, e, p, _ in rows if m["writer_note"]["action_needed"] == "예"]
    miss_reply = [m["no"] for m, p in need if p.get("reply_needed") == "아니오"]
    miss_act = [m["no"] for m, p in act if p.get("action_needed") == "아니오"]
    secs = sorted(s for *_, s in rows)
    med = secs[len(secs) // 2]

    L = [f"# Maildesk v2 분류 정확도 — GPT 작성 시험 메일 {len(rows)}건", "",
         f"- 실행: {datetime.now():%Y-%m-%d %H:%M} · 분류기: Claude(Claude Code CLI, 엔진과 같은 경로: 인용 제거 → 개인정보 가리기 → 분류)",
         "- 문제·정답: GPT가 작성(분류기와 출처가 다름). **정답은 GPT의 의도이며 사람 검토 전.**",
         f"- 기준: 모든 메일을 {RECEIVED[:10]} 오전에 받았다고 가정", "",
         "| 항목 | 맞음 | 정확도 |", "|---|---|---|"]
    for k, (a, n) in metrics.items():
        L.append(f"| {k} | {a}/{n} | {a / n:.0%} |" if n else f"| {k} | - | - |")
    L += ["", "| 업무상 중요한 실수 | 건수 |", "|---|---|",
          f"| 회신이 필요한데 '아니오'로 놓침 | {len(miss_reply)}/{len(need)} {miss_reply or ''} |",
          f"| 행동이 필요한데 '아니오'로 놓침 | {len(miss_act)}/{len(act)} {miss_act or ''} |",
          "", f"AI 처리 시간(분류만): 1건 중앙값 {med}초, 범위 {secs[0]}~{secs[-1]}초", "",
          "## 틀린 항목", "", "| 메일 | 항목 | 정답 | 예측 | 함정(GPT 메모) |", "|---|---|---|---|---|"]
    for m, e, p, _ in rows:
        n = m["writer_note"]
        for label, ev, pv in (("1차", e["cat1"], p.get("cat1")), ("2차", e["cat2"], p.get("cat2")),
                              ("회신", n["reply_needed"], p.get("reply_needed")),
                              ("행동", n["action_needed"], p.get("action_needed"))):
            if ev != pv:
                L.append(f"| {m['no']} | {label} | {ev} | {pv} | {n['trap']} |")
        ed = expected_due(n)
        if ed and p.get("due_date") != ed:
            L.append(f"| {m['no']} | 기한 | {ed} | {p.get('due_date')} | {n['trap']} |")
    out = ROOT / "results"
    (out / "v2_gpt20_predictions.json").write_text(json.dumps(preds, ensure_ascii=False, indent=2), encoding="utf-8")
    (out / "v2_gpt20_report.md").write_text("\n".join(L) + "\n", encoding="utf-8")
    print("\n".join(L[6:14]))


if __name__ == "__main__":
    main()
