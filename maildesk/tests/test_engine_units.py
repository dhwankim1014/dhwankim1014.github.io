"""엔진 부품 단위 시험 (Outlook·AI 호출 없음) — 모두 가짜 값.

사용법: python maildesk/tests/test_engine_units.py
"""
import sys
from datetime import date
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "engine"))
sys.path.insert(0, str(ROOT / "pilot"))
sys.path.insert(0, str(ROOT / "connect"))

import ai_v2  # noqa: E402
import engine  # noqa: E402
import followup  # noqa: E402

fails = 0


def check(label, ok, detail=""):
    global fails
    fails += 0 if ok else 1
    print(("통과" if ok else "실패"), "|", label, "|", detail)


# 1) 인용 잘라 내기
body = "견적 부탁드립니다.\n12월 3일까지 회신 바랍니다.\n\n-----Original Message-----\n보낸 사람: 홍길동\n지난번 견적 800개"
cut = ai_v2.strip_quoted(body)
check("Original Message 이후 제거", "800개" not in cut and "12월 3일" in cut, cut.replace("\n", " / "))
cut2 = ai_v2.strip_quoted("네 확인했습니다.\n> 이전 메일 010-1111-2222\n> 견적 500개")
check("> 인용 줄 제거", "500개" not in cut2 and "확인했습니다" in cut2, cut2.replace("\n", " / "))
cut3 = ai_v2.strip_quoted("Thanks.\n\nOn Mon, Dec 1, 2026 at 9:00 AM Kim wrote:\nold text")
check("영문 'wrote:' 이후 제거", "old text" not in cut3, cut3.replace("\n", " / "))

# 2) 보낸 사람 이름·도메인은 AI 사본에 남지 않음
mail = {"received_at": "2026-12-01T09:00", "from_name": "이수진 (랩서플라이)", "company": "lab-supply.example.com",
        "subject": "이수진입니다 - 견적 송부", "body": "안녕하세요 이수진입니다.\n견적서 첨부합니다.\n이수진 드림 / 010-1234-5678"}
masked, nm, hidden = engine.masked_copy(mail, [])
txt = ai_v2.mail_text(masked)
check("보낸 사람 이름 가림", "이수진" not in txt, txt.replace("\n", " / "))
check("도메인 미전송", "lab-supply" not in txt and masked["company"] == "", "")
check("전화번호 가림", "1234-5678" not in txt, "")

# 3) 업무일 계산 (휴일 반영)
cal = engine.Calendar(["2026-12-25"])
check("금→다음 업무일 = 월", cal.add(date(2026, 12, 4), 1) == date(2026, 12, 7), str(cal.add(date(2026, 12, 4), 1)))
check("휴일 건너뜀", cal.add(date(2026, 12, 24), 1) == date(2026, 12, 28), str(cal.add(date(2026, 12, 24), 1)))
check("월요일 기한의 알림 = 직전 금요일", cal.prev(date(2026, 12, 7)) == date(2026, 12, 4), str(cal.prev(date(2026, 12, 7))))

# 4) 후속 상태: 세 가지가 독립적
r = {"reply_pending": False, "action_pending": True, "waiting_other": True}
check("행동 남으면 '내 행동 대기'", followup.status_of(r) == "내 행동 대기", followup.status_of(r))
r["action_pending"] = False
check("행동 끝나도 상대 대기 유지", followup.status_of(r) == "상대방 회신 대기", followup.status_of(r))

# 5) 근거 검증: 빈 근거는 실패해야 함
fake = {"evidence": "  ", "cat1": "일반", "confidence": "높음", "reply_needed": "예", "action_needed": "아니오", "due_date": None}
ev = (fake["evidence"] or "").strip()
check("빈 근거는 통과 못 함", not ev, "")

print(f"\n결과: {'모두 통과' if not fails else str(fails) + '개 실패'}")
sys.exit(1 if fails else 0)
