"""013 example: nested JSON and minimum array size; no invented speech labels."""
DATAGUARD_PLUGIN_VERSION = 1
PROJECT_ID = "013"
MAPPING_MODE = "direct"

import re
from decimal import Decimal, InvalidOperation

def locate(payload, prop):
    value=payload
    for part in prop.split("."):
        match=re.fullmatch(r"([^\[\]]+)((?:\[\d+\])*)",part)
        if not match or not isinstance(value,dict) or match[1] not in value:
            return False,None
        value=value[match[1]]
        for index in re.findall(r"\[(\d+)\]",match[2]):
            index=int(index)
            if not isinstance(value,list) or index>=len(value):
                return False,None
            value=value[index]
    return True,value

def propose(entry, rules, data):
    found,value=locate(data["payload"],entry["prop"])
    if not found:
        return {"action":"hold","detail":"프로퍼티 미존재; 오류 해결로 단정 금지"}
    current=f"배열({len(value)}개)" if isinstance(value,list) else str(value)
    minimum=re.search(r"최소\s*(?:인덱스|항목|요소)\s*개수\s*:\s*(\d+)",entry["rule"])
    if minimum and isinstance(value,list):
        n=int(minimum[1])
        if len(value)>=n:
            return {"action":"existing","current":current,"detail":f"최소 요소 {n}개 기준 충족; 하위 항목은 공통 표준화에서 추가 대조"}
        return {"action":"hold","current":current,"detail":"실제 음성 세그먼트/어절 요소 부족; 추정 생성 금지"}
    # This example is intentionally conservative: no invented labels.
    return {"action":"hold","current":current,"detail":"원본 구문규칙과 수정 목표 확인 필요"}
