"""Maildesk 실사용 파일럿 — '오늘 메일 처리'

하는 일
1. Outlook의 실업무 폴더(기본 'Maildesk-실업무')에서 최근 메일을 읽는다 (다른 폴더는 열지 않음).
2. 이미 처리한 메일은 건너뛰고, 새 메일만 개인정보를 가린 뒤(mask.py) AI로 분류한다.
3. 회신이 필요한 메일은 회신 초안 3종을 만든다.
4. 검토 화면(pilot_data/maildesk_pilot.html)을 만들고, --serve 면 이 PC 안에서만 열리는 작은 서버로 띄운다.
   검토 화면에서 '처리 완료'를 누르면 처리 시간이 pilot_data/timing.jsonl 에 자동으로 쌓인다.

실제 메일 원문·결과는 모두 pilot_data/ 에만 저장되고, 이 폴더는 GitHub에 올라가지 않는다(.gitignore).
메일 발송·삭제·이동 기능은 없다.

사용법:
    python maildesk/pilot/run_today.py --serve            # 평소 사용 (실행 파일 '오늘메일처리.bat'이 이걸 부름)
    python maildesk/pilot/run_today.py --folder Maildesk-테스트 --limit 3   # 시험
"""
import argparse
import hashlib
import json
import os
import sys
import tempfile
import threading
import webbrowser
from datetime import datetime, timedelta, timezone
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

HERE = Path(__file__).resolve().parent
MD = HERE.parent
REPO = MD.parent
PD = Path(os.environ.get("MAILDESK_PILOT_DIR") or REPO / "pilot_data")  # 시험할 때는 다른 폴더로
sys.path.insert(0, str(MD / "connect"))
sys.path.insert(0, str(MD / "classify"))
sys.path.insert(0, str(MD))

import cli  # noqa: E402
import drafts  # noqa: E402
from build_tasks import build_tasks  # noqa: E402
from mask import load_names, mask_text  # noqa: E402
from outlook_reader import normalize_body  # noqa: E402

KST = timezone(timedelta(hours=9))
DEFAULT_CONFIG = {
    "folder": "Maildesk-실업무",
    "profile": "purchasing",
    "since_days": 7,
    "identity": "대학 연구실에서 구매·행정을 맡은 담당자",
    "signature": "[이름] 드림",
    "undecided": "단가, 금액, 납기, 재고, 결재·승인 여부, 서류 제출 일정 등",
    "port": 8770,
}
MAX_BODY = 6000


def load_json(path, default):
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except FileNotFoundError:
        return default


def save_json(path, data):
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def sender_email(item):
    try:
        if item.SenderEmailType == "EX":
            return item.Sender.GetExchangeUser().PrimarySmtpAddress or ""
        return item.SenderEmailAddress or ""
    except Exception:  # noqa: BLE001
        return ""


def read_folder(name, since_days, start_date=None):
    import win32com.client

    from outlook_check import find_test_folder

    ns = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
    folder = find_test_folder(ns, name)
    if folder is None:
        raise SystemExit(f"Outlook에서 '{name}' 폴더를 찾지 못했습니다. 계정 바로 아래에 이 이름으로 폴더를 만들어 주세요.")
    cutoff = datetime.now(KST) - timedelta(days=since_days)
    if start_date:  # Maildesk 기간 시작일 이전 메일(= 평소 방식으로 이미 처리한 메일)은 건너뜀
        cutoff = max(cutoff, datetime.fromisoformat(start_date).replace(tzinfo=KST))
    mails = []
    for item in folder.Items:
        if getattr(item, "Class", None) != 43:
            continue
        try:
            rt = item.ReceivedTime.astimezone(KST)
        except Exception:  # noqa: BLE001
            continue
        if rt.year > 4000 or rt < cutoff:
            continue
        body = normalize_body(item.Body or "")
        if len(body) > MAX_BODY:
            body = body[:MAX_BODY] + "\n[이하 생략: 긴 본문/이전 메일 인용]"
        email = sender_email(item)
        mails.append({
            "id": "R" + hashlib.sha1(item.EntryID.encode()).hexdigest()[:8],
            "received_at": rt.strftime("%Y-%m-%dT%H:%M"),
            "from_name": item.SenderName or "",
            "from_email": email,
            "company": email.split("@")[-1] if "@" in email else "",
            "subject": item.Subject or "",
            "body": body,
        })
    return sorted(mails, key=lambda m: m["received_at"])


def masked_copy(mail, names):
    counts = {}
    out = dict(mail)
    for key in ("subject", "body"):
        out[key], c = mask_text(mail[key], names)
        for k, v in c.items():
            counts[k] = counts.get(k, 0) + v
    out["from_name"] = "[발신자]"
    out["from_email"] = "[이메일]"  # 도메인(company)만 남긴다
    return out, counts


def make_handler(directory):
    class Handler(SimpleHTTPRequestHandler):
        def __init__(self, *a, **kw):
            super().__init__(*a, directory=str(directory), **kw)

        def log_message(self, *a):  # 콘솔 조용히
            pass

        def do_POST(self):
            if self.path != "/log":
                self.send_error(404)
                return
            n = int(self.headers.get("Content-Length", 0))
            raw = self.rfile.read(min(n, 100_000))
            try:
                rec = json.loads(raw)
                rec["server_at"] = datetime.now(KST).isoformat(timespec="seconds")
                with open(directory / "timing.jsonl", "a", encoding="utf-8") as f:
                    f.write(json.dumps(rec, ensure_ascii=False) + "\n")
                self.send_response(204)
            except Exception:  # noqa: BLE001
                self.send_response(400)
            self.end_headers()

    return Handler


def serve(port, page):
    httpd = ThreadingHTTPServer(("127.0.0.1", port), make_handler(PD))
    url = f"http://127.0.0.1:{port}/{page}"
    print(f"\n검토 화면: {url}\n이 창을 닫거나 Ctrl+C를 누르면 종료됩니다. (처리 시간 기록은 이 창이 켜져 있어야 저장됩니다)")
    threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        pass


def build_page(store, profile, now):
    mails = [s["mail"] for s in store["mails"].values()]
    mails.sort(key=lambda m: m["received_at"], reverse=True)
    preds = {i: s["pred"] for i, s in store["mails"].items()}
    tasks = build_tasks(preds, {m["id"]: m for m in mails}, now.replace(tzinfo=None))
    payload = {
        "mode": "pilot",
        "ref": now.strftime("%Y-%m-%dT%H:%M"),
        "mails": mails,
        "preds": preds,
        "rulePreds": {},
        "drafts": {i: s["drafts"] for i, s in store["mails"].items() if s.get("drafts")},
        "tasks": tasks,
        "taskAlerts": {t["id"]: t["alerts"] for t in tasks},
        "eval": None,
        "cats": {"cat1": list(profile["label_rules"]["cat1"]), "cat2": list(profile["label_rules"]["cat2"])},
        "logEndpoint": "/log",
    }
    blob = json.dumps(payload, ensure_ascii=False).replace("</", "<\\/")
    html = (MD / "app" / "template.html").read_text(encoding="utf-8").replace("/*__DATA__*/null", blob, 1)
    (PD / "maildesk_pilot.html").write_text(html, encoding="utf-8")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--folder")
    ap.add_argument("--since-days", type=int)
    ap.add_argument("--limit", type=int, help="새 메일 중 앞에서 N건만 (시험용)")
    ap.add_argument("--no-draft", action="store_true")
    ap.add_argument("--serve", action="store_true", help="검토 화면을 띄우고 처리 시간 기록 서버를 켬")
    ap.add_argument("--serve-only", action="store_true", help="메일 처리 없이 화면만 다시 띄움")
    ap.add_argument("--baseline", action="store_true", help="기준 기간: 평소 방식 처리 시간 기록 화면만 띄움")
    args = ap.parse_args()

    PD.mkdir(exist_ok=True)
    cfg = {**DEFAULT_CONFIG, **load_json(PD / "config.json", {})}
    if not (PD / "config.json").exists():
        save_json(PD / "config.json", cfg)
    if not (PD / "names.txt").exists():
        (PD / "names.txt").write_text("# AI로 보내기 전에 가릴 이름을 한 줄에 하나씩 적으세요 (본인, 교수님, 업체 담당자 등)\n",
                                      encoding="utf-8")
    profile = load_json(MD / "profiles" / f"{cfg['profile']}.json", None)
    store = load_json(PD / "store.json", {"mails": {}})
    now = datetime.now(KST)

    if args.baseline:
        cats = [c for c in profile["label_rules"]["cat2"] if c != "-"] + ["참고·광고"]
        page = (HERE / "baseline_template.html").read_text(encoding="utf-8").replace(
            "/*__CATS__*/[]", json.dumps(cats, ensure_ascii=False), 1)
        (PD / "baseline.html").write_text(page, encoding="utf-8")
        serve(cfg["port"], "baseline.html")
        return

    if not args.serve_only:
        folder = args.folder or cfg["folder"]
        names = load_names(PD / "names.txt")
        start = None
        if not args.folder:  # 실업무 폴더: 처음 실행한 날을 Maildesk 기간 시작일로 기록
            if not cfg.get("start_date"):
                cfg["start_date"] = now.strftime("%Y-%m-%d")
                save_json(PD / "config.json", cfg)
                print(f"Maildesk 사용 기간 시작일을 {cfg['start_date']}로 기록했습니다. 이날 이후 받은 메일만 처리합니다.")
            start = cfg["start_date"]
        mails = read_folder(folder, args.since_days or cfg["since_days"], start)
        new = [m for m in mails if m["id"] not in store["mails"]][: args.limit or None]
        print(f"'{folder}' 최근 {args.since_days or cfg['since_days']}일 메일 {len(mails)}건 중 새 메일 {len(new)}건 처리")
        if new:
            clf = cli.CLIClassifier(profile["label_rules"], now.strftime("%Y-%m-%dT%H:%M (%a)"),
                                    role=profile["role"], custom_schema=True)
            dsys = drafts.draft_system(cfg["identity"], cfg["signature"], cfg["undecided"])
            workdir = tempfile.mkdtemp(prefix="maildesk-pilot-")
            for k, m in enumerate(new, 1):
                masked, counts = masked_copy(m, names)
                pred = clf.classify(masked)
                entry = {"mail": m, "masked_counts": counts, "pred": pred, "drafts": None,
                         "processed_at": datetime.now(KST).isoformat(timespec="seconds")}
                if pred.get("reply_needed") == "Y" and not args.no_draft:
                    res = cli.call_claude(clf.exe, dsys, drafts.TASK, drafts.build_draft_input(masked, pred),
                                          drafts.DRAFT_SCHEMA, workdir)
                    if "_error" not in res:
                        entry["drafts"] = drafts.postprocess_drafts(res["structured_output"], masked, pred)
                store["mails"][m["id"]] = entry
                save_json(PD / "store.json", store)  # 1건마다 저장
                hidden = ", ".join(f"{k2} {v}" for k2, v in counts.items()) or "없음"
                print(f"  [{k}/{len(new)}] {m['received_at'][5:16]} {pred.get('cat1')}/{pred.get('cat2')} "
                      f"회신 {pred.get('reply_needed')} · 가린 정보: {hidden}", flush=True)

    build_page(store, profile, now)
    print(f"검토 화면 갱신: pilot_data/maildesk_pilot.html (누적 {len(store['mails'])}건)")
    if args.serve or args.serve_only:
        serve(cfg["port"], "maildesk_pilot.html")


if __name__ == "__main__":
    main()
