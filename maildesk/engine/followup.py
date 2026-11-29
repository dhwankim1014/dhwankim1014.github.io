"""후속 관리 — 보낸 편지함의 '메타데이터만' 읽어 이미 답한 메일을 찾고 상태를 갱신한다.

읽는 것: 보낸 메일의 보낸 시각, 답장 대상 ID(In-Reply-To). 본문·첨부는 읽지 않는다.

메일마다 세 가지를 따로 기록하고, 셋 다 끝나면 '완료'다.
- reply_pending  (내 답변 대기)   : 회신 필요한데 아직 답장 안 함. 목표 기한을 넘기면 'Maildesk: 답장 지연' 태그.
- action_pending (내 행동 대기)   : 제출·신청 등 내가 할 일이 남음.
- waiting_other  (상대방 회신 대기): '정보 보충 요청'을 추천받아 답장했고, 같은 상대의 새 메일을 기다림.
                                    목표(기본 3업무일)를 넘기면 'Maildesk: 후속 확인' 태그 + 알림 1회.
사용자가 Outlook(PC·휴대폰)에서 깃발을 '완료'로 바꾸면 사용자의 판단으로 보고 세 가지 모두 끝낸다.
한계: 실제로 보낸 내용은 읽지 않으므로 '상대방 회신 대기'는 추천 초안의 목적으로 추정한다.
"""
from datetime import date, datetime, timedelta, timezone

KST = timezone(timedelta(hours=9))
PR_IN_REPLY_TO = "http://schemas.microsoft.com/mapi/proptag/0x1042001F"
OL_FOLDER_SENT = 5
OL_MARK_COMPLETE = 5
OL_FLAG_COMPLETE = 1
LOOKBACK_DAYS = 21


def sent_metadata(eng):
    """감시 폴더가 속한 계정들의 보낸 편지함에서 (In-Reply-To → 첫 답장 시각) 만 모은다."""
    by_irt = {}
    cutoff = datetime.now(KST) - timedelta(days=LOOKBACK_DAYS)
    seen = set()
    for f in eng.folders:
        store = f.Store
        if store.StoreID in seen:
            continue
        seen.add(store.StoreID)
        items = store.GetDefaultFolder(OL_FOLDER_SENT).Items
        items.Sort("[SentOn]", True)
        for it in items:
            try:
                sent_on = it.SentOn.astimezone(KST)
            except Exception:  # noqa: BLE001
                continue
            if sent_on < cutoff:
                break
            try:
                irt = (it.PropertyAccessor.GetProperty(PR_IN_REPLY_TO) or "").strip()
            except Exception:  # noqa: BLE001
                irt = ""
            if irt and (irt not in by_irt or sent_on < by_irt[irt]):
                by_irt[irt] = sent_on
    return by_irt


def _tag(item, cat, on):
    cats = [c.strip() for c in (item.Categories or "").split(",") if c.strip()]
    if on and cat not in cats:
        cats.append(cat)
    if not on and cat in cats:
        cats.remove(cat)
    item.Categories = ", ".join(cats)


def status_of(r):
    if r.get("reply_pending"):
        return "내 답변 대기"
    if r.get("action_pending"):
        return "내 행동 대기"
    if r.get("waiting_other"):
        return "상대방 회신 대기"
    return "완료"


def update(eng):
    now = datetime.now(KST)
    today = now.date().isoformat()
    by_irt = sent_metadata(eng)
    recs = eng.state["mails"]
    changed = 0
    for imid, r in recs.items():
        p = r.get("pred") or {}
        if not r.get("done") or "error" in p or r.get("status") in (None, "완료", "사람 처리"):
            continue
        old = r["status"]
        try:
            item = eng.ns.GetItemFromID(r["entry_id"], r["store_id"])
        except Exception:  # noqa: BLE001
            continue  # 사용자가 옮기거나 지운 메일
        if getattr(item, "FlagStatus", 0) == OL_FLAG_COMPLETE:
            r.update(reply_pending=False, action_pending=False, waiting_other=False)
        replied = by_irt.get(imid)
        if replied and not r.get("replied_at"):
            r["replied_at"] = replied.isoformat(timespec="seconds")
            r["reply_pending"] = False
            if (r.get("draft") or {}).get("recommended") == "정보 보충 요청":
                r["waiting_other"] = True
                r["followup_due"] = eng.cal.add(replied.date(), eng.cfg["followup_bd"]).isoformat()
        if r.get("waiting_other"):
            conv, comp = r["mail"].get("conversation_id"), r["mail"].get("company")
            for o in recs.values():  # 같은 대화에서, 같은 상대(도메인)가, 내 답장 뒤에 보낸 새 메일
                m = o.get("mail") or {}
                if o is not r and conv and m.get("conversation_id") == conv and comp and m.get("company") == comp \
                        and m.get("received_ts", "") > r["replied_at"]:
                    r["waiting_other"] = False
                    break
        r["status"] = status_of(r)
        if eng.dry:
            changed += r["status"] != old
            continue
        overdue_reply = r.get("reply_pending") and r.get("due") and today > r["due"]
        overdue_follow = r.get("waiting_other") and today > r.get("followup_due", "9999")
        _tag(item, "Maildesk: 답장 지연", bool(overdue_reply))
        _tag(item, "Maildesk: 후속 확인", bool(overdue_follow))
        if overdue_follow and not r.get("follow_reminded"):
            item.ReminderSet = True
            item.ReminderTime = now + timedelta(minutes=5)
            r["follow_reminded"] = True
        if r["status"] == "완료" and getattr(item, "IsMarkedAsTask", False) and item.FlagStatus != OL_FLAG_COMPLETE:
            item.MarkAsTask(OL_MARK_COMPLETE)
        item.Save()
        if r["status"] != old:
            changed += 1
            eng.log(f"상태 변경: {r['mail']['subject'][:40]} — {old} → {r['status']}")
    eng.save()
    return changed


if __name__ == "__main__":
    print(date.today())
