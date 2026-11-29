"""실제 메일을 AI로 보내기 전에 개인정보를 가린다.

가리는 것: 이메일 주소, 링크, 전화번호(하이픈 유무·조사 붙음 포함), 주민등록번호, 카드번호,
          계좌·사업자번호 같은 긴 번호, 그리고 names.txt 에 적은 이름(본인, 교수님, 업체 담당자 등).
남기는 것: 날짜, 품번, 수량, 금액 — 분류·기한 추출에 필요한 정보.

이름은 [이름1], [이름2]처럼 번호를 붙여 가리고, 그 대응표를 돌려준다.
AI가 쓴 답장 초안은 PC 안에서 unmask()로 원래 이름을 되돌린다 (AI에는 실제 이름이 가지 않음).

한계: names.txt 에 없는 사람 이름(서명 등)은 자동으로 찾지 못한다.

주의(2026-11-29 수정): 파이썬의 \\b 는 한글도 '글자'로 보기 때문에 '010-1234-5678로'처럼
조사가 붙으면 경계로 인식하지 못해 번호가 새던 버그가 있었다. 숫자 경계는 (?<!\\d) (?!\\d) 로 판단한다.
"""
import re
from collections import Counter

ND = r"(?<![\d])"   # 앞이 숫자가 아님
NA = r"(?![\d])"    # 뒤가 숫자가 아님

RULES = [
    ("이메일", re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)+")),
    ("링크", re.compile(r"https?://[^\s<>\"']+|www\.[^\s<>\"']+")),
    ("주민번호", re.compile(ND + r"\d{6}[- ]?[1-4]\d{6}" + NA)),
    ("카드번호", re.compile(ND + r"\d{4}[- ]\d{4}[- ]\d{4}[- ]\d{4}" + NA)),
    ("전화번호", re.compile(ND + r"(?:\+82[-.\s]?|0)(?:1[016789]|2|[3-6][1-5]|70)[-.\s)]?\s?\d{3,4}[-.\s]?\d{4}" + NA)),
    ("전화번호", re.compile(ND + r"1[5-9]\d{2}-\d{4}" + NA)),  # 1588-0000 같은 대표번호
]
LONG_NUMBER = re.compile(ND + r"\d{2,6}(?:-\d{2,7}){1,3}" + NA + r"|" + ND + r"\d{10,16}" + NA)
DATE_LIKE = re.compile(r"\d{4}-\d{1,2}-\d{1,2}|\d{1,2}-\d{1,2}")


def _long_number(m):
    s = m.group(0)
    if DATE_LIKE.fullmatch(s) or sum(c.isdigit() for c in s) < 10:
        return s  # 날짜(2026-11-20)나 짧은 품번·주문번호는 그대로
    return "[번호]"


def mask_text(text, names=(), name_map=None):
    """가린 글과 무엇을 몇 개 가렸는지(Counter)를 돌려준다.
    name_map(dict)을 넘기면 이름 → [이름N] 대응을 그 dict에 채운다(여러 필드에서 같은 번호 유지)."""
    counts = Counter()
    for label, rx in RULES:
        text, n = rx.subn(f"[{label}]", text)
        counts[label] += n
    before = text.count("[번호]")
    text = LONG_NUMBER.sub(_long_number, text)
    counts["번호"] += text.count("[번호]") - before
    name_map = {} if name_map is None else name_map
    for name in sorted({n.strip() for n in names if n.strip()}, key=len, reverse=True):
        if name in text:
            token = name_map.setdefault(name, f"[이름{len(name_map) + 1}]")
            text, n = re.subn(re.escape(name), token, text)
            counts["이름"] += n
    return text, +counts


def unmask(text, name_map, extra=None):
    """AI가 돌려준 글에서 [이름N]과 extra 대응(예: [발신자] → 실제 이름)을 원래대로 되돌린다."""
    for name, token in (name_map or {}).items():
        text = text.replace(token, name)
    for token, value in (extra or {}).items():
        if value:
            text = text.replace(token, value)
    return text


def load_names(path):
    try:
        lines = path.read_text(encoding="utf-8").splitlines()
    except FileNotFoundError:
        return []
    return [ln.strip() for ln in lines if ln.strip() and not ln.startswith("#")]
