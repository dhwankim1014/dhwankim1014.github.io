"""Maildesk 1단계 엔진 — 클래식 Outlook에 새 메일이 오면 자동으로 분류·할 일·답장 초안·알림

하는 일 (메일 1건마다)
1. 감시 폴더(설정 folders)에 들어온 메일을 읽는다. InternetMessageId로 중복 처리를 막는다.
2. 이전 메일 인용을 잘라 내고, 개인정보(보낸 사람 이름 포함)를 가린 뒤 AI로 분류·할 일 추출(ai_v2.py).
   보낸 사람 이름·도메인은 AI로 보내지 않는다.
3. 회신이 필요하면 목적별 초안 3종을 받아, 추천 1건을 '원래 메일에 대한 답장 초안'으로 임시 보관함에 저장한다.
   가렸던 이름은 PC 안에서 원래대로 되돌린다. 같은 메일의 초안이 이미 있으면 다시 만들지 않는다. 발송하지 않는다.
4. Outlook 메일에 분류 태그, 할 일 깃발(요약·기한), 미리 알림을 단다.
5. 보낸 편지함의 시각·대화 정보만 읽어 이미 답한 메일을 찾고 상태를 갱신한다(followup.py).

하지 않는 것: 메일 발송, 삭제, 이동. 보낸 메일의 본문·첨부 읽기.

사용법
    python maildesk/engine/engine.py --once            # 감시 폴더를 한 번 훑고 끝
    python maildesk/engine/engine.py                   # 계속 실행: 새 메일이 오면 바로 처리 (Ctrl+C로 종료)
    python maildesk/engine/engine.py --once --dry-run  # Outlook에도 기록 파일에도 아무것도 쓰지 않고 결과만 출력
설정·기록: engine_data/ (GitHub에 올라가지 않음)
"""
import argparse
import hashlib
import html
import json
import os
import sys
import tempfile
import time
import traceback
from datetime import date, datetime, timedelta, timezone
from pathlib import Path

HERE = Path(__file__).resolve().parent
MD = HERE.parent
REPO = MD.parent
DATA = Path(os.environ.get("MAILDESK_ENGINE_DIR") or REPO / "engine_data")
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(MD / "pilot"))
sys.path.insert(0, str(MD / "connect"))

import ai_v2  # noqa: E402
from mask import load_names, mask_text, unmask  # noqa: E402
from outlook_reader import normalize_body  # noqa: E402

KST = timezone(timedelta(hours=9))
PR_IMID = "http://schemas.microsoft.com/mapi/proptag/0x1035001F"
PREFIX = "Maildesk"
OL_MARK_NO_DATE = 4
OL_FOLDER_DRAFTS = 16
MAX_BODY = 6000
MAX_ATTEMPTS = 3
RETRY_MINUTES = 10
DRAFT_BANNER = "[Maildesk 초안 — [확인 필요] 빈칸을 채우고 이 줄을 지운 뒤 직접 보내세요]"
DEFAULT_CONFIG = {
    "folders": ["Maildesk-테스트"],
    "my_name": "",
    "since_days": 3,
    "reply_target_bd": 1,
    "followup_bd": 3,
    "remind_hour": 9,
    "summary_folder": "Maildesk-요약",
    "summary_hour": 8,
    "sweep_minutes": 5,
    "holidays": ["2026-12-25", "2027-01-01"],
}


# ── 공통 ──────────────────────────────────────────────
def log(msg):
    line = f"{datetime.now(KST):%m-%d %H:%M:%S} {msg}"
    print(line, flush=True)
    try:
        with open(DATA / "log.txt", "a", encoding="utf-8") as f:
            f.write(line + "\n")
    except OSError:
        pass


def load_json(path, default):
    try:
        return json.loads(path.read_text(encoding="utf-8-sig"))
    except FileNotFoundError:
        return default


def save_json(path, data):
    tmp = path.with_suffix(".tmp")
    tmp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    tmp.replace(path)


class Calendar:
    """주말과 설정의 휴일(holidays)을 뺀 업무일 계산."""

    def __init__(self, holidays):
        self.h = set(holidays or [])

    def is_bd(self, d):
        return d.weekday() < 5 and d.isoformat() not in self.h

    def add(self, d, n):
        while n > 0:
            d += timedelta(days=1)
            if self.is_bd(d):
                n -= 1
        return d

    def prev(self, d):
        d -= timedelta(days=1)
        while not self.is_bd(d):
            d -= timedelta(days=1)
        return d


# ── Outlook 읽기 ───────────────────────────────────────
def imid_of(item):
    """실제로 받은 메일은 InternetMessageId(사본도 같음). 스크립트로 넣은 시험 메일처럼 그 값이 없을 때만
    시험 번호(MDId) 또는 Outlook 내부 번호로 구분한다(이런 항목은 사본이 없어 중복 위험이 없음)."""
    try:
        v = item.PropertyAccessor.GetProperty(PR_IMID)
        if v:
            return v.strip()
    except Exception:  # noqa: BLE001
        pass
    try:
        p = item.UserProperties.Find("MDId")
        if p is not None:
            return "test:" + p.Value
    except Exception:  # noqa: BLE001
        pass
    return "entry:" + hashlib.sha1(item.EntryID.encode()).hexdigest()[:16]


def sender_email(item):
    try:
        if item.SenderEmailType == "EX":
            return item.Sender.GetExchangeUser().PrimarySmtpAddress or ""
        return item.SenderEmailAddress or ""
    except Exception:  # noqa: BLE001
        return ""


def read_mail(item):
    rt = item.ReceivedTime.astimezone(KST)
    body = normalize_body(item.Body or "")
    email = sender_email(item)
    return {
        "received_at": rt.strftime("%Y-%m-%dT%H:%M"),
        "received_ts": rt.isoformat(timespec="seconds"),
        "from_name": item.SenderName or "",
        "company": email.split("@")[-1].lower() if "@" in email else "",
        "subject": item.Subject or "",
        "body": body,
        "conversation_id": getattr(item, "ConversationID", "") or "",
    }


def masked_copy(mail, names):
    """AI로 보낼 사본: 인용 제거 → 길이 제한 → 이름(보낸 사람 포함)·연락처 가리기."""
    sender_names = [mail["from_name"]] + [p for p in mail["from_name"].replace("(", " ").replace(")", " ").split()
                                          if len(p) >= 2]
    all_names = list(names) + [n for n in sender_names if n and "@" not in n]
    nm = {}
    body = ai_v2.strip_quoted(mail["body"])
    if len(body) > MAX_BODY:
        body = body[:MAX_BODY] + "\n[이하 생략]"
    out = {"received_at": mail["received_at"]}
    out["subject"], c1 = mask_text(mail["subject"], all_names, nm)
    out["body"], c2 = mask_text(body, all_names, nm)
    out["from_name"] = "[발신자]"
    out["company"] = ""
    return out, nm, dict(c1 + c2)


# ── Outlook 쓰기 ───────────────────────────────────────
def categories_for(pred, extra_review=False):
    cats = [f"{PREFIX}: {pred['cat2'] if pred['cat1'] == '일반' else pred['cat1']}"]
    if pred.get("urgency") == "상":
        cats.append(f"{PREFIX}: 긴급")
    if pred.get("needs_review") or extra_review:
        cats.append(f"{PREFIX}: 확인 필요")
    return cats


def set_categories(item, cats):
    keep = [c.strip() for c in (item.Categories or "").split(",") if c.strip() and not c.strip().startswith(PREFIX)]
    item.Categories = ", ".join(keep + cats)


def kst_at(d, hour):
    return datetime(d.year, d.month, d.day, hour, 0, tzinfo=KST)


def find_existing_draft(item, reply_subject, imid):
    drafts = item.Parent.Store.GetDefaultFolder(OL_FOLDER_DRAFTS).Items
    safe = reply_subject.replace("'", "''")
    try:
        # 주의: "[Subject] = '...'" 형식은 제목에 [ ] 가 있으면 아무것도 못 찾는다 → DASL 형식 사용
        for d in drafts.Restrict("@SQL=\"urn:schemas:httpmail:subject\" = '" + safe + "'"):
            p = d.UserProperties.Find("MDDraftFor")
            if p is not None and p.Value == imid:
                return d.EntryID
    except Exception:  # noqa: BLE001
        pass
    return None


def save_reply_draft(item, text, imid, warn_line=""):
    r = item.Reply()  # 저장 전까지는 메일함에 아무것도 생기지 않음
    existing = find_existing_draft(item, r.Subject, imid)
    if existing:
        return existing, False
    banner = DRAFT_BANNER + ("\n" + warn_line if warn_line else "") + "\n\n"
    if r.BodyFormat == 2:  # HTML
        esc = html.escape(banner + text).replace("\n", "<br>")
        r.HTMLBody = f"<div style=\"font-family:'Malgun Gothic',sans-serif\">{esc}</div><br>" + r.HTMLBody
    else:
        r.Body = banner + text + "\n\n" + (r.Body or "")
    r.UserProperties.Add("MDDraftFor", 1).Value = imid
    r.Save()  # 임시 보관함에 저장만 한다. 발송하지 않는다.
    return r.EntryID, True


# ── 엔진 ──────────────────────────────────────────────
class Engine:
    def __init__(self, dry_run=False):
        DATA.mkdir(exist_ok=True)
        self.dry = dry_run
        self.cfg = {**DEFAULT_CONFIG, **load_json(DATA / "config.json", {})}
        if not (DATA / "config.json").exists() and not dry_run:
            save_json(DATA / "config.json", self.cfg)
        if not (DATA / "names.txt").exists() and not dry_run:
            (DATA / "names.txt").write_text("# AI로 보내기 전에 가릴 이름을 한 줄에 하나씩 (본인, 교수님, 업체 담당자 등)\n",
                                            encoding="utf-8")
        self.cal = Calendar(self.cfg.get("holidays"))
        self.state = load_json(DATA / "state.json", {"mails": {}, "last_summary": None})
        self.exe = ai_v2.cli.find_claude()
        self.workdir = tempfile.mkdtemp(prefix="maildesk-engine-")
        self.log = log
        self.connect()

    def connect(self):
        import win32com.client

        from outlook_check import find_test_folder

        self.ns = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
        self.folders = []
        for name in self.cfg["folders"]:
            f = find_test_folder(self.ns, name)
            if f is None:
                log(f"폴더 '{name}'를 찾지 못했습니다 — 건너뜀")
            else:
                self.folders.append(f)

    def save(self):
        if not self.dry:  # dry-run은 기록 파일을 건드리지 않는다
            save_json(DATA / "state.json", self.state)

    # 메일 1건
    def process(self, item):
        if getattr(item, "Class", None) != 43:
            return
        imid = imid_of(item)
        rec = self.state["mails"].get(imid)
        now = datetime.now(KST)
        if rec and (rec.get("done") or now.isoformat() < rec.get("next_try", "")):
            return
        mail = read_mail(item)
        rec = rec or {}
        rec.update(mail={k: mail[k] for k in ("received_at", "received_ts", "from_name", "company", "subject",
                                              "conversation_id")},
                   entry_id=item.EntryID, store_id=item.Parent.StoreID, done=False)
        masked, name_map, hidden = masked_copy(mail, load_names(DATA / "names.txt"))
        rec["hidden"] = hidden
        t0 = time.time()
        pred, _ = ai_v2.classify(self.exe, self.workdir, masked, now.strftime("%Y-%m-%dT%H:%M (%a)"))
        if "error" in pred:
            rec["attempts"] = rec.get("attempts", 0) + 1
            if rec["attempts"] >= MAX_ATTEMPTS:
                rec.update(done=True, status="사람 처리", pred={"error": pred["error"]})
                log(f"분류 {MAX_ATTEMPTS}회 실패 → 사람 처리: {mail['subject'][:30]}")
                if not self.dry:
                    set_categories(item, [f"{PREFIX}: 확인 필요"])
                    item.Save()
            else:
                rec["next_try"] = (now + timedelta(minutes=RETRY_MINUTES)).isoformat()
                log(f"분류 실패({rec['attempts']}회) → {RETRY_MINUTES}분 뒤 다시 시도: {mail['subject'][:30]} ({pred['error'][:60]})")
            self.state["mails"][imid] = rec
            self.save()
            return
        rec["pred"] = pred
        extra_review = False
        draft_note = "-"
        if pred["reply_needed"] == "예":
            if pred["checks"]:
                draft_note = "보류(근거 확인 필요)"
                extra_review = True
            else:
                d, _ = ai_v2.draft(self.exe, self.workdir, masked, pred)
                if "error" in d:
                    draft_note = "실패"
                    extra_review = True
                else:
                    back = {"[발신자]": mail["from_name"], "[내 이름]": self.cfg["my_name"]}
                    texts = {x["purpose"]: unmask(x["body"], name_map, back) for x in d["drafts"]}
                    rec["draft"] = {"recommended": d["recommended"], "reason": d["recommend_reason"],
                                    "to_confirm": d["to_confirm"], "warnings": d["warnings"], "texts": texts}
                    if d["warnings"]:
                        extra_review = True
                    if not self.dry:
                        warn = ("※ 확인: " + "; ".join(d["warnings"])) if d["warnings"] else ""
                        eid, created = save_reply_draft(item, texts[d["recommended"]], imid, warn)
                        rec["draft"]["entry_id"] = eid
                        draft_note = "저장" if created else "이미 있음"
                    else:
                        draft_note = "(dry-run)"
        # 기한: 회신·제출 기한만 깃발 기한으로 쓴다(참고 일정은 제외). 회신 필요인데 기한이 없으면 응답 목표 적용.
        due = pred.get("due_date") if pred.get("due_kind") in ("회신 기한", "제출·행동 기한") else None
        if not due and pred["reply_needed"] == "예":
            due = self.cal.add(datetime.fromisoformat(mail["received_at"]).date(), self.cfg["reply_target_bd"]).isoformat()
        rec.update(due=due, reply_pending=pred["reply_needed"] == "예", action_pending=pred["action_needed"] == "예",
                   waiting_other=False)
        if not self.dry:
            set_categories(item, categories_for(pred, extra_review))
            if (rec["reply_pending"] or rec["action_pending"]) and item.Sent:
                item.MarkAsTask(OL_MARK_NO_DATE)
                item.FlagRequest = (pred.get("flag_text") or pred.get("todo") or "Maildesk 할 일")[:60]
                if due:
                    d0 = date.fromisoformat(due)
                    item.TaskStartDate = kst_at(d0, 12)
                    item.TaskDueDate = kst_at(d0, 12)
                    remind = kst_at(self.cal.prev(d0), self.cfg["remind_hour"])  # 기한 전 업무일 오전
                    item.ReminderSet = True
                    item.ReminderTime = remind if remind > now else now + timedelta(minutes=5)
            item.Save()
        rec.update(done=True, seconds=round(time.time() - t0, 1),
                   processed_at=now.isoformat(timespec="seconds"),
                   status="내 답변 대기" if rec["reply_pending"] else "내 행동 대기" if rec["action_pending"] else "완료")
        rec.pop("next_try", None)
        self.state["mails"][imid] = rec
        self.save()
        log(f"처리: {mail['subject'][:40]} → {pred['cat1']}/{pred['cat2']} · 회신 {pred['reply_needed']} · "
            f"행동 {pred['action_needed']} · 기한 {due or '-'} · 초안 {draft_note} "
            f"({rec['seconds']}초, 가린 정보 {sum(hidden.values())}개{', 확인 필요' if extra_review or pred['needs_review'] else ''})")

    def sweep(self):
        cutoff = datetime.now(KST) - timedelta(days=self.cfg["since_days"])
        for f in self.folders:
            items = f.Items
            items.Sort("[ReceivedTime]", True)
            for item in items:
                try:
                    if getattr(item, "Class", None) != 43:
                        continue
                    if item.ReceivedTime.astimezone(KST) < cutoff:
                        break
                    self.process(item)
                except Exception:  # noqa: BLE001
                    log("처리 중 오류: " + traceback.format_exc(limit=2).replace("\n", " | "))


# ── 한 번에 하나만 실행 ─────────────────────────────────
class SingleInstance:
    """engine_data/engine.lock — 다른 엔진이 최근 2분 안에 살아 있다고 기록했으면 실행하지 않는다."""

    def __init__(self):
        self.path = DATA / "engine.lock"

    def acquire(self):
        DATA.mkdir(exist_ok=True)
        if self.path.exists() and time.time() - self.path.stat().st_mtime < 120:
            return False
        self.beat()
        return True

    def beat(self):
        self.path.write_text(str(os.getpid()), encoding="utf-8")

    def release(self):
        try:
            self.path.unlink()
        except OSError:
            pass


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--once", action="store_true")
    ap.add_argument("--dry-run", action="store_true")
    args = ap.parse_args()
    lock = SingleInstance()
    if not args.dry_run and not lock.acquire():
        print("Maildesk 엔진이 이미 실행 중입니다. (2분 넘게 응답이 없으면 engine_data/engine.lock 을 지우고 다시 실행)")
        return
    try:
        eng = Engine(dry_run=args.dry_run)
        log(f"Maildesk 엔진 시작 — 감시 폴더: {[f.Name for f in eng.folders]}{' (dry-run)' if args.dry_run else ''}")
        eng.sweep()
        import followup
        followup.update(eng)
        if args.once:
            return
        import watcher
        watcher.run(eng, lock)
    finally:
        if not args.dry_run:
            lock.release()


if __name__ == "__main__":
    main()
