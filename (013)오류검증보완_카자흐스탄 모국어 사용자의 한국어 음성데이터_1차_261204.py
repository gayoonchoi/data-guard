
# -*- coding: utf-8 -*-
"""DataGuard ④ - 013 카자흐스탄 한국어 음성데이터 검증."""
import argparse
import csv
import json
import re
from pathlib import Path
from collections import defaultdict, deque, Counter
from decimal import Decimal, InvalidOperation

from openpyxl import load_workbook


HOLD = "수정값 확인 필요 (미적용)"


def text(value):
    return "" if value is None else str(value).strip()


def json_text(value):
    return json.dumps(value, ensure_ascii=False)


def normalize_path(value):
    return text(value).replace("\\", "/").strip("/").casefold()


def base_name(value):
    p = Path(normalize_path(value))
    stem = re.sub(r"_\d+차$", "", p.stem)
    return stem + p.suffix


def full_name(name, folder):
    name = text(name).replace("\\", "/")
    folder = text(folder).replace("\\", "/")

    if name and folder and "/" not in name:
        return folder.rstrip("/") + "/" + name

    return name


# ==========================================================
# 1. 검사결과서 분석
# ==========================================================

def read_inspection(path):
    wb = load_workbook(
        path, read_only=True, data_only=True
    )

    errors = defaultdict(list)
    rules = defaultdict(dict)
    summary = {}

    try:
        for ws in wb:
            print(f"[검사결과서] {ws.title}", flush=True)

            match = re.match(r"(\d+)\.\s*(.*)", ws.title)
            group = match.group(1) if match else ""
            title = match.group(2) if match else ws.title

            headers = None
            stack = []
            summary_rows = []

            for n, row in enumerate(
                ws.iter_rows(values_only=True), 1
            ):
                if not any(v is not None for v in row):
                    continue

                if "종합 현황" in title:
                    summary_rows.append([text(v) for v in row])

                if "검사 구문규칙" in title and n >= 3:
                    if len(row) < 12:
                        continue

                    names = [
                        (i, text(v))
                        for i, v in enumerate(row[:4])
                        if text(v)
                    ]

                    if len(names) != 1:
                        continue

                    depth, name = names[0]

                    if depth > len(stack):
                        continue

                    stack = stack[:depth] + [name]

                    if text(row[4]):
                        rules[group][tuple(stack)] = tuple(
                            row[4:12]
                        )

                kind_match = re.fullmatch(
                    r"(파일|구조|형식) 오류 목록", title
                )

                if not kind_match:
                    continue

                kind = kind_match.group(1)
                values = [text(v) for v in row]

                if "파일명" in values and "검사 항목" in values:
                    headers = {
                        v: i for i, v in enumerate(values) if v
                    }
                    continue

                if headers is None:
                    continue

                def get(key):
                    i = headers.get(key)
                    return values[i] if i is not None else ""

                name = full_name(
                    get("파일명"), get("파일경로")
                )
                item = get("검사 항목")
                msg = get("오류 메시지")
                prop = get("검사 프로퍼티")

                if kind == "구조":
                    prop = msg

                if not any((name, item, prop, msg)):
                    continue

                errors[(group, kind)].append({
                    "sheet": ws.title,
                    "row": n,
                    "group": group,
                    "kind": kind,
                    "name": name,
                    "item": item,
                    "property": prop,
                    "rule": get("검사 규칙"),
                    "message": msg
                })

            if summary_rows:
                summary[ws.title] = summary_rows

    finally:
        wb.close()

    return errors, rules, summary


# ==========================================================
# 2. 실제 JSON 파일 검색
# ==========================================================

def index_json_files(root):
    index = defaultdict(list)

    for path in root.rglob("*"):
        if not path.is_file() or path.is_symlink():
            continue

        if path.suffix.lower() != ".json":
            continue

        if not path.resolve().is_relative_to(root.resolve()):
            continue

        index[base_name(path.name)].append(path)

    return index


def resolve_file(index, name):
    if not text(name):
        return None, "파일명 공백"

    requested = Path(normalize_path(name))
    candidates = index.get(base_name(name), [])

    if re.search(r"_\d+차$", requested.stem):
        candidates = [
            p for p in candidates
            if p.name.casefold() == requested.name
        ]

    if not candidates:
        return None, "파일 미발견 · 삭제·제외 이력 확인 필요"

    parent = requested.parent

    if str(parent) != ".":
        expected = parent.parts

        candidates = [
            p for p in candidates
            if tuple(
                x.casefold()
                for x in p.parent.parts[-len(expected):]
            ) == expected
        ]

        if not candidates:
            return None, "상대경로 불일치"

    if len(candidates) != 1:
        return None, "동명 또는 보완 회차 후보 중복"

    return candidates[0], ""


# ==========================================================
# 3. JSON 프로퍼티 및 검사 규칙 확인
# ==========================================================

def property_tokens(prop):
    pattern = (
        r"[A-Za-z_][\w-]*"
        r"(?:\[\d+\]|\.[A-Za-z_][\w-]*)*"
    )

    if not re.fullmatch(pattern, prop):
        raise ValueError("지원하지 않는 프로퍼티 경로")

    tokens = []

    for m in re.finditer(
        r"([A-Za-z_][\w-]*)|\[(\d+)\]", prop
    ):
        tokens.append(
            int(m.group(2))
            if m.group(2) is not None
            else m.group(1)
        )

    return tokens


def get_value(data, tokens):
    value = data

    for key in tokens:
        value = value[key]

    return value


def rule_path(tokens):
    return tuple(
        "{}" if isinstance(t, int) else t
        for t in tokens
    )


def number(value):
    try:
        result = Decimal(str(value))
        return result if result.is_finite() else None
    except (InvalidOperation, ValueError, TypeError):
        return None


def allowed_values(raw):
    if raw in (None, ""):
        return None

    if isinstance(raw, str):
        try:
            parsed = json.loads(raw)

            if isinstance(parsed, list):
                return parsed
        except ValueError:
            pass

        return [
            v.strip()
            for v in raw.split(",")
            if v.strip()
        ]

    return [raw]


def validate_value(value, spec):
    """명시적으로 확인 가능한 규칙만 검증."""

    typ, required, valid, low, high, pattern, other, nullable = spec

    if value is None:
        return nullable == "Y"

    types = {
        "string": str,
        "integer": int,
        "number": (int, float),
        "array": list,
        "object": dict,
        "boolean": bool
    }

    if typ not in types:
        return False

    if not isinstance(value, types[typ]):
        return False

    if typ in ("number", "integer"):
        if isinstance(value, bool) or number(value) is None:
            return False

    if other not in (None, "", False, "false"):
        return False

    if other in (False, "false") and typ != "object":
        return False

    allowed = allowed_values(valid)

    if allowed is not None:
        if typ in ("number", "integer"):
            if number(value) not in [number(v) for v in allowed]:
                return False
        elif value not in allowed:
            return False

    if pattern:
        if not isinstance(value, str):
            return False

        if re.fullmatch(str(pattern), value) is None:
            return False

    measure = (
        len(value)
        if typ in ("string", "array", "object")
        else value
    )

    if low not in (None, ""):
        if number(measure) is None or number(low) is None:
            return False

        if number(measure) < number(low):
            return False

    if high not in (None, ""):
        if number(measure) is None or number(high) is None:
            return False

        if number(measure) > number(high):
            return False

    return True


def validate_tree(value, path, rules):
    spec = rules.get(path)

    if spec is None or not validate_value(value, spec):
        return False

    if isinstance(value, list):
        child_path = path + ("{}",)

        if child_path not in rules:
            return False

        return all(
            validate_tree(v, child_path, rules)
            for v in value
        )

    if isinstance(value, dict):
        fields = {
            k[-1]: rule
            for k, rule in rules.items()
            if len(k) == len(path) + 1
            and k[:-1] == path
        }

        if not fields:
            return False

        if spec[6] in (False, "false"):
            if set(value) - set(fields):
                return False

        for key, rule in fields.items():
            if key not in value:
                if rule[1] == "Y":
                    return False

            elif not validate_tree(
                value[key], path + (key,), rules
            ):
                return False

    return True


# ==========================================================
# 4. 보완 전후 문구 생성
# ==========================================================

def propose_change(error, current, rules, tokens):
    prop_path = rule_path(tokens)
    spec = rules.get(prop_path)

    if spec is None:
        return HOLD, "해당 검사 구문규칙 확인 필요"

    old = error["message"]

    # 기존 빈 배열 오류가 실제 데이터에서 채워진 경우
    if old == "[]" and isinstance(current, list):
        if current and validate_tree(current, prop_path, rules):
            return (
                "현재 배열값 규칙 충족 확인 · "
                "기존 보완 이력 확인 필요 (미적용)",
                "현재 배열 및 하위 항목 대조 결과 충족. "
                "⑤ 담당자 승인 필요"
            )

        return HOLD, "필수 배열 또는 하위 항목 확인 필요"

    # 명시적 문자열 유효값 대조
    if spec[0] == "string" and isinstance(current, str):
        allowed = allowed_values(spec[2])

        if allowed:
            canonical = lambda s: re.sub(
                r"\s+", "", str(s)
            ).casefold()

            try:
                parsed_old = json.loads(old)
            except ValueError:
                parsed_old = old

            candidates = [
                v for v in allowed
                if isinstance(v, str)
                and canonical(v) == canonical(parsed_old)
                and validate_value(v, spec)
            ]

            if (
                len(candidates) == 1
                and current == parsed_old
                and current != candidates[0]
                and not validate_value(current, spec)
            ):
                target = candidates[0]

                return (
                    f"{json_text(current)} → "
                    f"{json_text(target)} 수정 필요 (미적용)",
                    "검사 규칙상 유일한 표기 일치값"
                )

    if validate_tree(current, prop_path, rules):
        return (
            HOLD,
            "현재값 규칙 충족 · 기존 오류 및 변경 이력 확인"
        )

    return HOLD, "실제 오류값 확인 · 목표값 근거 추가 필요"


def verify_errors(errors, rules, root):
    index = index_json_files(root)
    cache = {}
    counts = Counter()

    for records in errors.values():
        for e in records:
            e["before"] = (
                "검사 당시 오류: " + e["message"]
                if e["message"]
                else "검사 당시 오류값 확인 필요"
            )

            e["after"] = HOLD
            e["current"] = ""
            e["actual_file"] = ""
            e["note"] = ""

            path, issue = resolve_file(index, e["name"])

            if issue:
                e["status"] = issue
                e["note"] = issue

                if "파일 미발견" in issue:
                    e["after"] = "파일 미발견 · 이력 확인 필요 (미적용)"

                counts[e["status"]] += 1
                continue

            e["actual_file"] = str(path)

            try:
                if path not in cache:
                    try:
                        cache[path] = (
                            json.loads(
                                path.read_text(encoding="utf-8-sig")
                            ),
                            None
                        )
                    except (OSError, ValueError) as exc:
                        cache[path] = (None, str(exc))

                data, read_error = cache[path]

                if read_error:
                    raise ValueError(read_error)

                if e["kind"] != "형식":
                    raise ValueError(
                        "파일·구조 오류는 별도 검토 필요"
                    )

                tokens = property_tokens(e["property"])
                current = get_value(data, tokens)

                e["current"] = json_text(current)

                e["after"], e["note"] = propose_change(
                    e, current,
                    rules.get(e["group"], {}),
                    tokens
                )

                e["status"] = (
                    "수정 제안 (미적용)"
                    if "→" in e["after"]
                    else "수동 확인 필요"
                )

            except Exception as exc:
                e["status"] = "수동 확인 필요"
                e["note"] = str(exc)

            counts[e["status"]] += 1

    return counts


# ==========================================================
# 5. 기존 보완결과서 양식에 반영
# ==========================================================

def record_key(name, item, prop, kind):
    return (
        normalize_path(name),
        text(item),
        text(prop) if kind != "파일" else ""
    )


def fill_report(draft, output, errors):
    wb = load_workbook(draft)

    updated = Counter()
    mismatches = []

    try:
        for ws in wb:
            match = re.fullmatch(
                r"(\d+)\.\s*(파일|구조|형식) 보완 목록",
                ws.title
            )

            if not match:
                continue

            group, kind = match.groups()
            lookup = defaultdict(deque)

            for e in errors.get((group, kind), []):
                key = record_key(
                    e["name"], e["item"],
                    e["property"], kind
                )
                lookup[key].append(e)

            headers = None

            for rownum, cells in enumerate(ws.iter_rows(), 1):
                values = [text(c.value) for c in cells]

                if (
                    "파일명" in values
                    and "보완 전" in values
                    and "보완 후" in values
                ):
                    headers = {
                        v: i for i, v in enumerate(values) if v
                    }
                    continue

                if headers is None:
                    continue

                def get(key):
                    i = headers.get(key)
                    return values[i] if i is not None else ""

                name = full_name(
                    get("파일명"), get("파일경로")
                )
                item = get("오류 유형") or get("보완 항목")
                prop = get("프로퍼티")

                if not any((name, item, prop)):
                    continue

                key = record_key(name, item, prop, kind)

                if not lookup[key]:
                    mismatches.append([
                        ws.title, rownum, name,
                        item, prop, "초안 매칭 실패"
                    ])
                    continue

                e = lookup[key].popleft()

                changes = {
                    "보완 전": e["before"],
                    "보완 후": e["after"],
                    "비고": e["note"]
                }

                for col, value in changes.items():
                    if col in headers:
                        cells[headers[col]].value = value

                updated[ws.title] += 1

            for records in lookup.values():
                for e in records:
                    mismatches.append([
                        e["sheet"], e["row"], e["name"],
                        e["item"], e["property"],
                        "초안에서 해당 오류행 미발견"
                    ])

        # 신규 결과 파일만 생성한다.
        # 원본 및 기존 결과 파일은 덮어쓰지 않는다.
        with output.open("xb") as stream:
            wb.save(stream)

    finally:
        wb.close()

    return updated, mismatches


# ==========================================================
# 6. 검증 로그 생성
# ==========================================================

def save_logs(output, errors, counts, updated,
              mismatches, summary):

    log = output.with_name(
        output.stem + "_확인필요.csv"
    )

    with log.open(
        "x", encoding="utf-8-sig", newline=""
    ) as f:

        writer = csv.writer(f)

        writer.writerow([
            "검사시트", "검사행", "파일명",
            "오류유형", "프로퍼티", "검사규칙",
            "검사당시오류", "현재확인값",
            "실제파일", "보완후제안", "상태", "비고"
        ])

        for records in errors.values():
            for e in records:
                writer.writerow([
                    e["sheet"], e["row"], e["name"],
                    e["item"], e["property"], e["rule"],
                    e["message"], e["current"],
                    e["actual_file"], e["after"],
                    e["status"], e["note"]
                ])

    match_log = output.with_name(
        output.stem + "_초안매칭확인.csv"
    )

    with match_log.open(
        "x", encoding="utf-8-sig", newline=""
    ) as f:
        writer = csv.writer(f)
        writer.writerow([
            "시트", "행", "파일명",
            "오류유형", "프로퍼티", "상태"
        ])
        writer.writerows(mismatches)

    summary_path = output.with_name(
        output.stem + "_검증요약.json"
    )

    result = {
        "전체 오류행": sum(counts.values()),
        "검사 종합 현황": summary,
        "검증 상태": dict(counts),
        "초안 반영": dict(updated),
        "초안 매칭 불일치": len(mismatches),
        "실제 보완 완료": 0,
        "결과 Excel": str(output)
    }

    with summary_path.open(
        "x", encoding="utf-8"
    ) as f:
        json.dump(
            result, f,
            ensure_ascii=False, indent=2
        )

    print(json_text(result), flush=True)


# ==========================================================
# 7. DataGuard 실행 인자
# ==========================================================

def main():
    parser = argparse.ArgumentParser(
        description="013 음성데이터 보완결과서 작성"
    )

    parser.add_argument(
        "--inspection", required=True, type=Path
    )
    parser.add_argument(
        "--data-dir", required=True, type=Path
    )
    parser.add_argument(
        "--draft", required=True, type=Path
    )
    parser.add_argument(
        "--output", required=True, type=Path
    )

    args = parser.parse_args()

    inspection = args.inspection.resolve()
    draft = args.draft.resolve()
    root = args.data_dir.resolve()

    if not inspection.is_file():
        raise ValueError("검사결과서를 찾을 수 없습니다.")

    if not draft.is_file():
        raise ValueError("보완결과서 초안이 없습니다.")

    if not root.is_dir():
        raise ValueError("라벨링 데이터 폴더가 없습니다.")

    output = args.output.resolve()

    if output.is_dir() or output.suffix.lower() != ".xlsx":
        output = output / draft.name

    if output in (inspection, draft):
        raise ValueError("원본 Excel 덮어쓰기 금지")

    if output.is_relative_to(root):
        raise ValueError(
            "라벨링 원본 밖에 결과 폴더를 지정하세요."
        )

    output.parent.mkdir(
        parents=True, exist_ok=True
    )

    artifacts = [
        output,
        output.with_name(output.stem + "_확인필요.csv"),
        output.with_name(output.stem + "_초안매칭확인.csv"),
        output.with_name(output.stem + "_검증요약.json")
    ]

    if any(p.exists() for p in artifacts):
        raise FileExistsError(
            "기존 결과 파일이 있습니다. 새 출력 폴더를 지정하세요."
        )

    print("[1/4] 검사결과서 분석", flush=True)

    errors, rules, summary = read_inspection(
        inspection
    )

    for key, records in errors.items():
        print(
            f"그룹 {key[0]} / {key[1]} 오류: "
            f"{len(records):,}건",
            flush=True
        )

    print("[2/4] 실제 JSON 및 검사 규칙 대조", flush=True)

    counts = verify_errors(errors, rules, root)

    print("[3/4] 보완결과서 초안 반영", flush=True)

    updated, mismatches = fill_report(
        draft, output, errors
    )

    print("[4/4] 검증 로그 생성", flush=True)

    save_logs(
        output, errors, counts,
        updated, mismatches, summary
    )

    print("실제 보완 완료: 0건 (④ 단계)", flush=True)
    print(f"결과 파일: {output}", flush=True)


if __name__ == "__main__":
    main()
