# -*- coding: utf-8 -*-
import re
from decimal import Decimal, InvalidOperation

DATAGUARD_PLUGIN_VERSION = 1
PROJECT_ID = "007"
MAPPING_MODE = "csv_row"


def result(action, detail, current):
    return {
        "action": action,
        "detail": detail,
        "current": str(current)
    }


def number(value):
    try:
        n = Decimal(str(value).strip())
        return n if n.is_finite() else None
    except (InvalidOperation, ValueError):
        return None


def spelling(value):
    return re.sub(r"[\s_]+", "", str(value)).casefold()


def parse_rules(rules):
    fields = {}

    for r in rules:
        if len(r) < 12:
            continue

        if not r[0] or any(r[1:4]):
            continue

        if r[4] not in (
            "integer", "number", "string",
            "boolean", "array", "object", "null"
        ):
            continue

        key = str(r[0]).strip()
        fields.setdefault(key, []).append(tuple(r[4:12]))

    return fields


def numeric_ok(value, spec):
    typ, required, allowed, low, high, pattern, other, nullable = spec

    if typ not in ("integer", "number"):
        return False

    if pattern or other:
        return False

    n = number(value)

    if n is None:
        return False

    if typ == "integer" and n != n.to_integral_value():
        return False

    if low not in (None, ""):
        lo = number(low)
        if lo is None or n < lo:
            return False

    if high not in (None, ""):
        hi = number(high)
        if hi is None or n > hi:
            return False

    if allowed not in (None, ""):
        values = [
            number(v.strip())
            for v in str(allowed).split(",")
        ]

        if None in values or n not in values:
            return False

    return True


def propose(entry, rules, data):

    if data.get("kind") != "csv":
        return result("hold", "CSV 데이터 유형 확인 필요", "")

    if entry.get("group") not in (1, 2, 3, 4, 5):
        return result("hold", "사업 그룹 확인 필요", "")

    header = data.get("header", ())
    rows = data.get("rows", ())
    row = data.get("row", ())

    fields = parse_rules(rules)

    kind = str(entry.get("kind", "")).strip()
    error = str(entry.get("error", "")).strip()
    prop = str(entry.get("prop") or "").strip()
    rule = str(entry.get("rule") or "").strip()

    if (
        not header
        or len(header) != len(set(header))
        or any(not str(v).strip() for v in header)
        or not fields
    ):
        return result("hold", "헤더 또는 구문규칙 확인 필요", "")

    # 1. 구조 오류: 정의되지 않은 Key
    if kind == "구조" and error == "정의되지 않은 Key":

        keys = [
            k.strip()
            for k in (prop or str(entry.get("msg") or "")).split(",")
            if k.strip()
        ]

        if not keys or any(k in fields for k in keys):
            return result("hold", "검사 오류와 구문규칙 대조 필요", prop)

        present = [k for k in keys if k in header]

        if not present:
            return result(
                "existing",
                "검사 당시 오류 컬럼이 실제 CSV 헤더에 존재하지 않음",
                ", ".join(keys)
            )

        if len(keys) != 1:
            return result(
                "hold",
                "복수 컬럼 오류의 개별 수정 후보 확인 필요",
                ", ".join(present)
            )

        old = present[0]

        targets = [
            k for k in fields
            if spelling(k) == spelling(old)
        ]

        if (
            len(targets) == 1
            and len(fields[targets[0]]) == 1
            and targets[0] not in header
            and row
            and len(row) == len(header)
        ):
            return {
                "action": "rename_column",
                "old": old,
                "new": targets[0],
                "current": old,
                "detail": (
                    "실제 헤더와 해당 그룹 구문규칙 대조 결과 "
                    "유일한 컬럼명 변경 후보 확인"
                )
            }

        return result(
            "hold",
            "정확한 목표 컬럼명 확인 필요. 임의 제거 금지",
            old
        )

    # 2. 형식 오류: 수치 유효범위
    if kind == "형식" and error == "value 유효범위 오류":

        specs = fields.get(prop, [])

        if prop not in header or len(specs) != 1:
            return result(
                "hold",
                "실제 컬럼 또는 구문규칙 확인 필요",
                prop
            )

        spec = specs[0]

        match = re.fullmatch(
            r"\s*(최댓값|최대값|최솟값|최소값)\s*:\s*(\S+)\s*",
            rule
        )

        if not match:
            return result("hold", "지원하지 않는 범위 규칙", rule)

        idx = 4 if match[1] in ("최댓값", "최대값") else 3
        limit = number(match[2])

        if limit is None or number(spec[idx]) != limit:
            return result("hold", "검사 범위와 구문규칙 불일치", rule)

        column = header.index(prop)

        current = (
            row[column]
            if row and len(row) == len(header)
            else "참조행 확인 필요"
        )

        if rows and all(
            len(record) == len(header)
            and numeric_ok(record[column], spec)
            for record in rows
        ):
            return result(
                "existing",
                f"{prop} 컬럼 전체 {len(rows):,}개 행의 수치 규칙 충족",
                current
            )

        return result(
            "hold",
            "전체 컬럼 규칙 충족 미확인. 임의 수치 치환 금지",
            current
        )

    # 3. 미지원 오류
    return result(
        "hold",
        "별도 검증이 필요한 오류 유형",
        error
    )