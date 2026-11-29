"""실시간 감시 — Outlook의 '새 항목 추가' 신호(ItemAdd)를 받아 바로 처리하고,
몇 분마다 한 번씩 빠진 메일·후속 상태·아침 요약을 점검한다.
- 메일이 한꺼번에 많이 오면 신호가 일부 빠질 수 있어서 주기 점검을 함께 한다.
- Outlook이 재시작되는 등 연결이 끊기면 30초 뒤 다시 연결하고 신호를 다시 등록한다.
"""
import time
import traceback

import pythoncom
import win32com.client

import followup
import summary
from engine import log

QUEUE = []


class ItemsEvents:
    def OnItemAdd(self, item):  # noqa: N802 — Outlook 이벤트 이름
        try:
            QUEUE.append((item.EntryID, item.Parent.StoreID))
        except Exception:  # noqa: BLE001
            pass


def subscribe(eng):
    return [win32com.client.DispatchWithEvents(f.Items, ItemsEvents) for f in eng.folders]


def checkup(eng):
    eng.sweep()
    followup.update(eng)
    summary.maybe_send(eng)


def run(eng, lock=None):
    keep = subscribe(eng)  # 이벤트 연결이 사라지지 않게 참조를 붙잡아 둔다
    log("실시간 감시 중 — 새 메일이 오면 바로 처리합니다. (종료: Ctrl+C)")
    last = 0.0
    while True:
        try:
            pythoncom.PumpWaitingMessages()
            while QUEUE:
                entry_id, store_id = QUEUE.pop(0)
                eng.process(eng.ns.GetItemFromID(entry_id, store_id))
            if time.time() - last > eng.cfg["sweep_minutes"] * 60:
                last = time.time()
                checkup(eng)
            if lock:
                lock.beat()
            time.sleep(0.5)
        except KeyboardInterrupt:
            log("종료합니다.")
            return
        except Exception:  # noqa: BLE001 — Outlook 연결 끊김 등
            log("연결 오류 → 30초 뒤 다시 연결: " + traceback.format_exc(limit=1).replace("\n", " | "))
            time.sleep(30)
            try:
                eng.connect()
                keep = subscribe(eng)  # noqa: F841
                last = 0.0  # 다시 연결되면 바로 빠진 메일을 점검
            except Exception:  # noqa: BLE001
                log("다시 연결 실패 — 계속 시도합니다.")
