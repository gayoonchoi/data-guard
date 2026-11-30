
# -*- coding: utf-8 -*-
"""
DataGuard Agent - 022 근로감독관 LLM 학습데이터
구문정확성 보완결과서 자동 작성

원본 Excel 및 라벨링데이터 변경 없음
Python 3.10 이상 / openpyxl
"""

import argparse
import csv
import json
import re

from pathlib import Path
from collections import defaultdict, Counter
from functools import lru_cache

from openpyxl import load_workbook


# ============================================================
# 1. 기본 설정
# ============================================================

GROUP_FOLDERS = {
    2: ["administrative_interpretation_dialog"],
}

MISSING = object()


def normalize(value):
    return re.sub(r"\s+", "", str(value or "")).casefold()


def text(value):
    return "" if value is None else str(value).strip()


def group_number(sheet_name):
    match = re.match(r"\s*(\d+)\s*\.", sheet_name)
    return int(match.group(1)) if match else 0


def safe_value(value):
    if value is MISSING:
        return "프로퍼티 미발견"

    if isinstance(value, str):
        return json.dumps(value, ensure_ascii=False)[:10000]

    return json.dumps(
        value, ensure_ascii=False, default=str
    )[:10000]


# ============================================================
# 2. Excel 헤더 자동 탐색
# ============================================================

def find_header(ws, required):

    required = [normalize(x) for x in required]

    for row in ws.iter_rows(
        min_row=1,
        max_row=min(ws.max_row, 100)
    ):
        columns = {
            normalize(cell.value): cell.column
            for cell in row
            if cell.value is not None
        }

        if all(name in columns for name in required):
            return row[0].row, columns

    return None, {}


def find_column(columns, aliases):

    for alias in aliases:
        key = normalize(alias)

        if key in columns:
            return columns[key]

    return None


def get_cell(ws, row, column):

    if column is None:
        return None

    return ws.cell(row, column).value


# ============================================================
# 3. 검사결과서 오류 목록 추출
# ============================================================

def read_inspection(path):

    wb = load_workbook(path, data_only=True)
    errors = []

    for ws in wb.worksheets:

        if not any(
            word in normalize(ws.title)
            for word in (
                "파일오류목록",
                "구조오류목록",
                "형식오류목록"
            )
        ):
            continue

        header, columns = find_header(
            ws, ["파일명", "검사 항목"]
        )

        if header is None:
            print("헤더 확인 필요:", ws.title)
            continue

        file_col = find_column(columns, ["파일명"])
        item_col = find_column(columns, ["검사 항목"])
        rule_col = find_column(columns, ["검사 규칙"])
        prop_col = find_column(columns, ["검사 프로퍼티"])

        msg_col = find_column(
            columns,
            ["오류 메시지", "상세 내용", "오류 내용"]
        )

        for row in range(header + 1, ws.max_row + 1):

            filename = text(get_cell(ws, row, file_col))

            if not re.search(
                r"\.(jsonl?|txt|csv)(?:\s|$|\()",
                filename,
                re.IGNORECASE
            ):
                continue

            errors.append({
                "sheet": ws.title,
                "group": group_number(ws.title),
                "row": row,
                "filename": filename,
                "item": text(get_cell(ws, row, item_col)),
                "rule": text(get_cell(ws, row, rule_col)),
                "property": text(get_cell(ws, row, prop_col)),
                "message": text(get_cell(ws, row, msg_col)),
            })

    wb.close()
    return errors


# ============================================================
# 4. 파일명과 레코드 번호 분리
# ============================================================

def split_filename(value):

    value = str(value).replace("\\", "/").strip()

    # 예: dialogue.json (36955)
    match = re.match(
        r"^(.*\.(?:jsonl?|txt|csv))\s*\((\d+)\)\s*$",
        value,
        re.IGNORECASE
    )

    if match:
        return match.group(1), int(match.group(2))

    # 제4장(2).jsonl의 (2)는 파일명 자체이므로 유지
    return value, None


def canonical_filename(value):

    name, record = split_filename(value)

    p = Path(name)

    stem = re.sub(r"_\d+차$", "", p.stem)

    return (stem + p.suffix).casefold(), record


# ============================================================
# 5. 실제 라벨링데이터 검색
# ============================================================

def build_file_index(data_dir):

    index = defaultdict(list)

    for path in data_dir.rglob("*"):

        if (
            path.is_file()
            and path.suffix.lower() in (".json", ".jsonl")
        ):
            name, _ = canonical_filename(path.name)
            index[name].append(path)

    return index


def resolve_file(error, index, data_dir):

    original, record = split_filename(error["filename"])
    key, _ = canonical_filename(original)

    candidates = index.get(key, [])

    if not candidates:
        return None, record, "파일 미발견"

    # 검사결과서에 상대 경로가 있는 경우 우선 사용
    if "/" in original:

        relative = original.casefold()

        matched = [
            p for p in candidates
            if p.relative_to(data_dir).as_posix().casefold()
            == relative
        ]

        if len(matched) == 1:
            return matched[0], record, "상대 경로 일치"

    # 확인된 데이터 그룹 폴더 우선 사용
    folders = GROUP_FOLDERS.get(error["group"], [])

    if folders:

        matched = [
            p for p in candidates
            if any(
                folder.casefold() in
                [part.casefold() for part in p.parts]
                for folder in folders
            )
        ]

        if len(matched) == 1:
            return matched[0], record, "데이터 그룹 일치"

    if len(candidates) == 1:
        return candidates[0], record, "파일명 일치"

    return (
        None,
        record,
        f"동일 파일명 {len(candidates)}개: "
        "데이터 그룹 확인 필요"
    )


# ============================================================
# 6. JSON / JSONL 읽기
# ============================================================

@lru_cache(maxsize=8)
def read_json(path):

    with Path(path).open(
        "r", encoding="utf-8-sig"
    ) as f:
        raw = f.read()

    # JSONL 확장자라도 전체 JSON 배열일 수 있음
    try:
        return json.loads(raw)

    except json.JSONDecodeError:

        records = []

        for line in raw.splitlines():

            if line.strip():
                records.append(json.loads(line))

        return records


def get_record(data, record_number):

    if isinstance(data, dict):

        if "dialogue" in data:

            if record_number not in (None, 1):
                raise ValueError("레코드 번호 불일치")

            return data

        for key in ("data", "records", "items"):

            if isinstance(data.get(key), list):
                data = data[key]
                break

    if isinstance(data, list):

        # 단일 대화 배열
        if data and all(
            isinstance(x, dict) and "role" in x
            for x in data
        ):
            if record_number not in (None, 1):
                raise ValueError("레코드 번호 불일치")

            return {"dialogue": data}

        # 여러 레코드가 있는 JSON 배열
        if record_number is None:

            if len(data) != 1:
                raise ValueError(
                    "복수 레코드: 검사 레코드 번호 확인 필요"
                )

            record = data[0]

        else:

            # 검사결과서 레코드 번호는 1부터 시작한다고 가정
            if record_number < 1 or record_number > len(data):
                raise IndexError("레코드 번호 범위 초과")

            record = data[record_number - 1]

        if isinstance(record, list):
            return {"dialogue": record}

        if isinstance(record, dict):
            return record

    raise ValueError("지원되지 않는 레코드 구조")


def read_property(record, property_path):

    tokens = re.findall(
        r"([^\.\[\]]+)|\[(\d+)\]",
        property_path
    )

    current = record

    for key, index in tokens:

        try:

            if key:
                current = current[key]
            else:
                current = current[int(index)]

        except (KeyError, IndexError, TypeError):
            return MISSING

    return current


# ============================================================
# 7. 검사 규칙 분석
# ============================================================

def extract_pattern(rule):

    match = re.search(
        r"유효\s*패턴\s*[:：]\s*(.*)",
        rule,
        re.DOTALL
    )

    if not match:
        return None

    return match.group(1).strip()


def check_rule(value, rule):

    if value is MISSING:
        return False

    if not isinstance(value, str):
        return False

    pattern = extract_pattern(rule)

    if pattern is None:
        return None

    try:
        return re.search(pattern, value) is not None

    except re.error:
        return None


# ============================================================
# 8. 보완 후 상태 작성
# ============================================================

def create_recommendation(value, rule, role, property_path):

    role_name = {
        "assistant": "답변",
        "user": "질문",
        "system": "시스템 지시문"
    }.get(role, "실제 내용")

    pattern = extract_pattern(rule)

    if value is MISSING:
        return (
            f"{property_path} 프로퍼티의 존재 여부와 "
            "레코드 구조를 확인하여 보완 필요."
        )

    if not isinstance(value, str):
        return (
            f"{property_path} 값을 구문규칙에 맞는 "
            "문자열로 보완 필요. 실제 내용 확인 필요."
        )

    # 참고문서 및 질문 구조 검사
    if pattern and "<참고문서>" in pattern and "질문:" in pattern:

        issues = []

        if value.count("<참고문서>") != 1:
            issues.append(
                "참고문서 구분자가 정확히 한 번 "
                "존재하도록 보완"
            )

        if value.count("질문:") != 1:
            issues.append(
                "질문 구분자가 정확히 한 번 "
                "존재하도록 보완"
            )

        if "<참고문서>" in value and "질문:" in value:

            start = value.find("<참고문서>")
            end = value.find("질문:")

            if start >= end:
                issues.append(
                    "참고문서 구분자와 질문 구분자 "
                    "순서를 구문규칙에 맞게 보완"
                )

            else:

                document = value[
                    start + len("<참고문서>"):end
                ].strip()

                question = value[
                    end + len("질문:"):
                ].strip()

                if not document:
                    issues.append(
                        "참고문서 구분자와 질문 구분자 "
                        "사이에 원천 자료에 근거한 실제 "
                        "참고문서 본문 입력"
                    )

                if not question:
                    issues.append(
                        "질문 구분자 뒤에 실제 질문 입력"
                    )

        if not issues:
            issues.append(
                "참고문서 및 질문 구조를 검사 "
                "정규표현식과 대조하여 보완"
            )

        return (
            "; ".join(issues)
            + " 필요. 의미팀 확인 필요."
        )

    # content 공백 오류
    if not value.strip():

        return (
            f"원천 자료에 근거한 실제 {role_name} 내용을 "
            "입력하여 공백이 아닌 문자열로 보완 필요. "
            "의미팀 확인 필요."
        )

    return (
        f"{property_path} 실제값을 검사 규칙 "
        f"'{rule}'에 맞도록 보완 필요."
    )


def reported_recommendation(error):

    # 현재 실제값을 확인하지 못한 경우
    # 검사 당시 기록에 근거한 제안만 작성

    message = error["message"]

    if message in ('""', "''"):
        message = ""

    suggestion = create_recommendation(
        message,
        error["rule"],
        "",
        error["property"]
    )

    return "검사 당시 오류 기준 수정 제안: " + suggestion


# ============================================================
# 9. 오류행별 실제 데이터 검증
# ============================================================

def verify_error(error, index, data_dir):

    result = dict(error)

    result.update({
        "actual_file": "",
        "actual_value": "",
        "record_number": "",
        "status": "확인 필요",
        "before": (
            f"검사 당시 오류: {error['message']}"
        ),
        "after": "",
    })

    path, record_number, match_status = resolve_file(
        error, index, data_dir
    )

    result["record_number"] = record_number
    result["match_status"] = match_status

    if path is None:

        result["status"] = "파일 확인 필요"

        result["after"] = (
            match_status + ". "
            + reported_recommendation(error)
            + " 실제 보완 완료 여부 미확인."
        )

        return result

    result["actual_file"] = str(path)

    try:

        data = read_json(str(path))

        record = get_record(data, record_number)

        value = read_property(
            record, error["property"]
        )

        result["actual_value"] = safe_value(value)

        result["before"] = (
            f"검사 당시 오류: {error['message']}\n"
            f"현재 확인값: {safe_value(value)}"
        )

        role_path = re.sub(
            r"\.content$", ".role", error["property"]
        )

        role = read_property(record, role_path)

        if role is MISSING:
            role = ""

        valid = check_rule(value, error["rule"])

        if valid is True:

            result["status"] = "현재 규칙 충족"

            result["after"] = (
                f"{error['property']}의 현재값이 "
                "검사 규칙을 충족함을 확인. "
                "검사 당시와 동일한 레코드인지 확인 후 "
                "보완 완료 여부 확정 필요."
            )

        elif valid is False:

            result["status"] = "보완 필요"

            result["after"] = create_recommendation(
                value,
                error["rule"],
                role,
                error["property"]
            )

        else:

            result["status"] = "규칙 확인 필요"

            result["after"] = (
                "검사 정규표현식 또는 규칙 해석 확인 필요. "
                "보완 완료 여부 미확정."
            )

    except (OSError, ValueError, IndexError, TypeError) as exc:

        result["status"] = "레코드 확인 필요"

        result["after"] = (
            f"실제 데이터 확인 제한: {exc}. "
            + reported_recommendation(error)
        )

    return result


# ============================================================
# 10. 보완결과서 오류행 매칭
# ============================================================

def update_report(draft_path, results):

    wb = load_workbook(draft_path)

    used = set()
    updated = 0

    for ws in wb.worksheets:

        sheet_name = normalize(ws.title)

        if not any(
            word in sheet_name
            for word in (
                "형식보완목록",
                "구조보완목록",
                "파일보완목록"
            )
        ):
            continue

        header, columns = find_header(ws, ["파일명"])

        if header is None:
            print("보완결과서 헤더 미발견:", ws.title)
            continue

        filename_col = find_column(columns, ["파일명"])

        item_col = find_column(
            columns, ["검사 항목", "오류 유형", "오류 항목"]
        )

        property_col = find_column(
            columns, ["검사 프로퍼티", "프로퍼티"]
        )

        before_col = find_column(
            columns,
            ["보완 전", "보완 전 상태", "보완전상태"]
        )

        after_col = find_column(
            columns,
            ["보완 후", "보완 후 상태", "보완후상태"]
        )

        if after_col is None:
            print("보완 후 상태 컬럼 미발견:", ws.title)
            continue

        group = group_number(ws.title)

        for row in range(header + 1, ws.max_row + 1):

            filename = text(
                get_cell(ws, row, filename_col)
            )

            if not filename:
                continue

            name, number = canonical_filename(filename)

            matches = []

            for idx, result in enumerate(results):

                if idx in used:
                    continue

                if group != result["group"]:
                    continue

                other_name, other_number = canonical_filename(
                    result["filename"]
                )

                if name != other_name:
                    continue

                if number != other_number:
                    continue

                item = text(get_cell(ws, row, item_col))

                if item and normalize(item) != normalize(
                    result["item"]
                ):
                    continue

                prop = text(get_cell(ws, row, property_col))

                if prop and prop != result["property"]:
                    continue

                matches.append(idx)

            # 여러 오류행이 매칭되면 임의 선택하지 않음
            if len(matches) != 1:
                continue

            idx = matches[0]
            result = results[idx]

            if before_col:
                ws.cell(row, before_col).value = result["before"]

            ws.cell(row, after_col).value = result["after"]

            result["report_sheet"] = ws.title
            result["report_row"] = row

            used.add(idx)
            updated += 1

    for idx, result in enumerate(results):

        if idx not in used:
            result["report_sheet"] = ""
            result["report_row"] = ""
            result["report_match"] = "보완결과서 행 확인 필요"

        else:
            result["report_match"] = "반영 완료"

    return wb, updated


# ============================================================
# 11. 검증 로그 생성
# ============================================================

def write_log(output_path, results):

    log_path = output_path.with_name(
        output_path.stem + "_검증로그.csv"
    )

    fields = [
        ("sheet", "검사 시트"),
        ("row", "검사 행"),
        ("filename", "오류 파일명"),
        ("item", "검사 항목"),
        ("property", "검사 프로퍼티"),
        ("rule", "검사 규칙"),
        ("message", "검사 오류 메시지"),
        ("actual_file", "실제 파일 경로"),
        ("record_number", "레코드 번호"),
        ("actual_value", "실제 확인값"),
        ("match_status", "파일 매칭 상태"),
        ("status", "검증 상태"),
        ("before", "보완 전 상태"),
        ("after", "보완 후 상태"),
        ("report_sheet", "반영 시트"),
        ("report_row", "반영 행"),
        ("report_match", "Excel 반영 상태"),
    ]

    def csv_safe(value):

        value = "" if value is None else str(value)

        if value.startswith(("=", "+", "-", "@", "\t", "\r")):
            return "'" + value

        return value

    with log_path.open(
        "w", encoding="utf-8-sig", newline=""
    ) as f:

        writer = csv.writer(f)

        writer.writerow([label for _, label in fields])

        for result in results:

            writer.writerow([
                csv_safe(result.get(key, ""))
                for key, _ in fields
            ])

    return log_path


# ============================================================
# 12. DataGuard 표준 실행 인터페이스
# ============================================================

def main():

    parser = argparse.ArgumentParser(
        description="022 TTA 보완결과서 자동 작성"
    )

    parser.add_argument("--inspection", required=True)
    parser.add_argument("--data-dir", required=True)
    parser.add_argument("--draft", required=True)
    parser.add_argument("--output", required=True)

    args = parser.parse_args()

    inspection = Path(args.inspection).resolve()
    data_dir = Path(args.data_dir).resolve()
    draft = Path(args.draft).resolve()
    output = Path(args.output).resolve()

    if not inspection.is_file():
        raise FileNotFoundError("검사결과서 경로 확인 필요")

    if not draft.is_file():
        raise FileNotFoundError("보완결과서 초안 경로 확인 필요")

    if not data_dir.is_dir():
        raise FileNotFoundError("라벨링데이터 폴더 확인 필요")

    if output in (inspection, draft):
        raise ValueError("원본 Excel 덮어쓰기 금지")

    if data_dir in output.parents:
        raise ValueError("라벨링데이터 폴더 내부 출력 금지")

    if output.suffix.lower() != ".xlsx":
        raise ValueError("출력 확장자는 .xlsx여야 합니다.")

    if output.exists():
        raise FileExistsError("기존 결과물 덮어쓰기 금지")

    print("[1] 검사결과서 분석")

    errors = read_inspection(inspection)

    if not errors:
        raise ValueError("검사결과서 오류행을 추출하지 못했습니다.")

    print("전체 오류행:", len(errors))

    print("[2] 라벨링데이터 인덱스 생성")

    index = build_file_index(data_dir)

    print("탐색 파일 수:", sum(map(len, index.values())))

    print("[3] 실제 데이터 검증")

    results = [
        verify_error(error, index, data_dir)
        for error in errors
    ]

    print("[4] 보완결과서 작성")

    wb, updated = update_report(draft, results)

    output.parent.mkdir(parents=True, exist_ok=True)

    wb.save(output)
    wb.close()

    log = write_log(output, results)

    counts = Counter(
        result["status"] for result in results
    )

    print("=" * 60)
    print("전체 오류행:", len(errors))
    print("Excel 반영:", updated)
    print("Excel 미반영:", len(errors) - updated)

    for status, count in counts.items():
        print(f"{status}: {count}건")

    print("보완 완료 자동 집계: 0건")
    print("Excel:", output)
    print("검증로그:", log)

    if updated != len(errors):
        print(
            "주의: 미반영 오류행은 검증로그에서 "
            "확인하여 수동 검토해야 합니다."
        )


if __name__ == "__main__":
    main()
