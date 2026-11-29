"""Maildesk 시험 흔적 정리 — 지운 편지함으로 옮긴다(영구 삭제 아님).

지우는 것 (Maildesk가 만든 것만):
1. 임시 보관함: 제목에 [MD테스트]가 있고 Maildesk 표시(MDDraftFor)가 붙은 답장 초안
2. 'Maildesk-요약' 폴더: 안의 항목이 모두 'Maildesk 아침 요약'일 때만 폴더째
3. 'Maildesk-테스트' 폴더: 시험 표시(MDId)가 붙은 시험 메일 (폴더 자체는 남김)
사용자가 쓴 초안이나 다른 메일은 건드리지 않는다.

사용법: python maildesk/tools/cleanup_test.py          # 미리보기(목록만)
        python maildesk/tools/cleanup_test.py --apply  # 실제로 지운 편지함으로 이동
"""
import sys
from pathlib import Path

import win32com.client

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "connect"))
from outlook_check import find_test_folder  # noqa: E402

APPLY = "--apply" in sys.argv
ns = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
test = find_test_folder(ns)
if test is None:
    sys.exit("'Maildesk-테스트' 폴더를 찾지 못했습니다.")
store = test.Store

# 1) 임시 보관함의 Maildesk 시험 초안
drafts = store.GetDefaultFolder(16).Items.Restrict("@SQL=\"urn:schemas:httpmail:subject\" LIKE '%MD테스트%'")
targets = [d for d in drafts if d.UserProperties.Find("MDDraftFor") is not None]
print(f"[임시 보관함] Maildesk 시험 초안 {len(targets)}건")
for d in targets:
    print("  -", d.Subject)

# 2) 요약 폴더
root = test.Parent
summ = next((f for f in root.Folders if f.Name == "Maildesk-요약"), None)
summ_ok = False
if summ is not None:
    subs = [it.Subject or "" for it in summ.Items]
    summ_ok = all(s.startswith("Maildesk 아침 요약") for s in subs)
    print(f"[Maildesk-요약 폴더] 항목 {len(subs)}건 — {'모두 아침 요약이라 폴더째 정리' if summ_ok else '다른 항목이 있어 건드리지 않음'}")
else:
    print("[Maildesk-요약 폴더] 없음")

# 3) 테스트 폴더의 시험 메일
tests = [it for it in test.Items if it.UserProperties.Find("MDId") is not None]
print(f"[Maildesk-테스트] 시험 메일 {len(tests)}건 (폴더는 남김)")

if not APPLY:
    print("\n미리보기만 했습니다. 실제로 옮기려면 --apply")
    sys.exit(0)
for d in targets:
    d.Delete()
if summ is not None and summ_ok:
    summ.Delete()
for it in tests:
    it.Delete()
left = len([d for d in store.GetDefaultFolder(16).Items.Restrict(
    "@SQL=\"urn:schemas:httpmail:subject\" LIKE '%MD테스트%'") if d.UserProperties.Find("MDDraftFor") is not None])
print(f"\n정리 완료(지운 편지함으로 이동). 남은 시험 초안 {left}건, 테스트 폴더 항목 {test.Items.Count}건, "
      f"요약 폴더 {'없음' if not any(f.Name == 'Maildesk-요약' for f in root.Folders) else '남아 있음'}")
