"""아침 요약 — 하루 한 번(설정 summary_hour 이후 첫 실행 때) '오늘 할 일' 요약 메일을
'Maildesk-요약' 폴더에 넣는다. 메일을 '보내는' 것이 아니라 내 메일함 폴더에 저장만 한다(휴대폰에서도 보임).
"""
from datetime import datetime, timedelta, timezone

KST = timezone(timedelta(hours=9))
PR_MESSAGE_FLAGS = "http://schemas.microsoft.com/mapi/proptag/0x0E070003"
OL_POST_ITEM = 6
WD = "월화수목금토일"


def build_text(state, today):
    t = today.isoformat()
    soon = (today + timedelta(days=3)).isoformat()
    rows = {"기한 지남": [], "오늘 마감": [], "답장 대기": [], "3일 안 마감": [], "상대방 회신 대기": []}
    for r in state["mails"].values():
        p = r.get("pred") or {}
        st, due = r.get("status"), r.get("due")
        if st in (None, "완료", "사람 처리"):
            continue
        who = f"{r['mail']['from_name']}, " if r["mail"].get("from_name") else ""
        line = f"· {p.get('flag_text') or r['mail']['subject'][:30]} ({who}기한 {due or '없음'})"
        if st == "상대방 회신 대기":
            rows["상대방 회신 대기"].append(line)
        elif due and due < t:
            rows["기한 지남"].append(line)
        elif due == t:
            rows["오늘 마감"].append(line)
        elif st == "내 답변 대기":
            rows["답장 대기"].append(line)
        elif due and due <= soon:
            rows["3일 안 마감"].append(line)
    total = sum(len(v) for v in rows.values())
    lines = [f"Maildesk 아침 요약 — {today:%m/%d}({WD[today.weekday()]})", ""]
    for k, v in rows.items():
        if v:
            lines += [f"[{k}] {len(v)}건", *v, ""]
    if not total:
        lines.append("오늘 챙길 일이 없습니다.")
    lines += ["", "답장 초안은 임시 보관함에 있습니다. 보내기 전에 [확인 필요] 빈칸을 꼭 채우세요."]
    return total, "\n".join(lines)


def maybe_send(eng):
    now = datetime.now(KST)
    today = now.date()
    if now.hour < eng.cfg["summary_hour"] or eng.state.get("last_summary") == today.isoformat() or not eng.folders:
        return False
    total, text = build_text(eng.state, today)
    if eng.dry:
        print(text)
        return True
    root = eng.folders[0].Parent  # 감시 폴더가 있는 계정의 최상위
    name = eng.cfg["summary_folder"]
    folder = next((f for f in root.Folders if f.Name == name), None) or root.Folders.Add(name)
    subject = f"Maildesk 아침 요약 · {today:%m/%d}({WD[today.weekday()]})"
    for it in folder.Items:  # 같은 날 요약이 이미 있으면 다시 만들지 않음(재시작·중복 실행 대비)
        if (it.Subject or "").startswith(subject):
            eng.state["last_summary"] = today.isoformat()
            eng.save()
            return False
    item = folder.Items.Add(OL_POST_ITEM)
    item.PropertyAccessor.SetProperty(PR_MESSAGE_FLAGS, 1)  # '받은 메일'로 보이게 (첫 저장 전)
    item.Subject = f"{subject} · 챙길 일 {total}건"
    item.Body = text
    item.MessageClass = "IPM.Note"
    item.Save()
    item.UnRead = True
    item.Save()
    eng.state["last_summary"] = today.isoformat()
    eng.save()
    return True
