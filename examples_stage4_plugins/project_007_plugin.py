"""007 example: CSV row identifiers and conservative schema/range proposals."""
DATAGUARD_PLUGIN_VERSION = 1
PROJECT_ID = "007"
MAPPING_MODE = "csv_row"

import re
from decimal import Decimal, InvalidOperation

def spelling(value):
    return re.sub(r"[\s_]+", "", str(value)).casefold()

def decimal(value):
    try:
        v = Decimal(str(value))
        return v if v.is_finite() else None
    except (InvalidOperation, ValueError):
        return None

def numeric_ok(value, rule):
    if len(rule) < 8 or rule[0] not in ("integer", "number") or rule[5] or rule[6]:
        return False
    n = decimal(value)
    if n is None or (rule[0] == "integer" and n != n.to_integral_value()):
        return False
    for i in (3, 4):
        if rule[i] not in (None, ""):
            bound = decimal(rule[i])
            if bound is None or (i == 3 and n < bound) or (i == 4 and n > bound):
                return False
    if rule[2] not in (None, "") and n not in [decimal(x.strip()) for x in str(rule[2]).split(",")]:
        return False
    return True

def propose(entry, rules, data):
    fields = {}
    for r in rules:
        if len(r) >= 12 and r[0] and not any(r[1:4]) and r[4] in ("integer", "number", "string", "boolean", "array", "object", "null"):
            fields.setdefault(str(r[0]).strip(), []).append(r[4:12])
    header = data["header"]
    prop = entry["prop"]
    if entry["kind"] == "구조" and entry["error"] == "정의되지 않은 Key":
        keys = [x.strip() for x in prop.split(",") if x.strip()]
        if not keys or not fields or any(k in fields for k in keys):
            return {"action":"hold","detail":"오류 키 및 구문규칙 확인 필요"}
        if all(k not in header for k in keys):
            return {"action":"existing","detail":"오류 컬럼이 실제 헤더에 없음","current":", ".join(keys)}
        if len(keys) == 1 and keys[0] in header:
            old = keys[0]
            targets = [k for k in fields if spelling(k) == spelling(old)]
            if len(targets) == 1 and len(fields[targets[0]]) == 1 and targets[0] not in header:
                return {"action":"rename_column","old":old,"new":targets[0],"detail":"정확한 규칙 컬럼과 철자 대조","current":old}
        return {"action":"hold","detail":"복수 컬럼 또는 목표 불확실: 임의 삭제/변경 금지"}
    if entry["kind"] == "형식" and entry["error"] == "value 유효범위 오류":
        if prop in header and len(fields.get(prop, [])) == 1:
            idx=header.index(prop); current=data["row"][idx]; rule=fields[prop][0]
            if data["rows"] and all(numeric_ok(row[idx],rule) for row in data["rows"]):
                return {"action":"existing","current":current,"detail":"해당 컬럼 전체 규칙 충족; 현재 참조행과 원래 행 동일성 미확정"}
            return {"action":"hold","current":current,"detail":"수치 오류 또는 전체 규칙 미확인; 임의 상하한 치환 금지"}
    return {"action":"hold","detail":"지원하지 않는 오류 유형"}
