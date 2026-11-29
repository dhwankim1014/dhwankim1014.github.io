"""GPT가 쓴 시험 메일을 Gmail에 복사·붙여넣기 하기 좋은 목록(md)으로 만든다.

사용법: python maildesk/tools/make_send_list.py
결과: 테스트메일_보내기.md (저장소 맨 위 폴더)
"""
import json
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
mails = json.loads((ROOT / "data" / "gpt_testmails_v1.json").read_text(encoding="utf-8"))["mails"]
L = ["# 테스트 메일 보내기 목록 (GPT 작성 가상 메일 20건)", "",
     "Gmail에서 학교 메일 주소로 한 통씩 보내세요. 제목은 [MD테스트]를 포함해 그대로 복사합니다.",
     "모든 이름·회사·연락처는 가상입니다. '의도' 줄은 GPT가 생각한 정답 초안이니 **보내지 마세요**(본문에 넣지 않기).", ""]
for m in mails:
    n = m["writer_note"]
    L += [f"## {m['no']}. {m['subject']}", "", "```", m["body"], "```", "",
          f"의도: {n['intended_cat']} · 회신 {n['reply_needed']} · 행동 {n['action_needed']} · 기한 {n['due']} · 함정: {n['trap']}", ""]
out = ROOT.parent / "테스트메일_보내기.md"
out.write_text("\n".join(L), encoding="utf-8")
print("저장:", out)
