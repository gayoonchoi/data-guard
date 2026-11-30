# -*- coding: utf-8 -*-
"""
DataGuard: 검사결과서 + 원본 라벨링데이터 + 기존 보완결과서 => 새 보완결과서

사용:
  python 맞춤검증.py --inspection "검사결과서.xlsx" \
      --data-dir "라벨링데이터_폴더" \
      --draft "보완결과서_초안.xlsx" \
      --output "새_보완결과서.xlsx"

외부 패키지 없음 (Python 3.9 이상, 표준 라이브러리만 사용).
기존 Excel ZIP의 변경 대상 워크시트 내 D/E 셀 값만 부분 치환합니다.
원본 보완결과서와 원본 라벨링데이터는 수정하지 않습니다.
이 스크립트는 수정 제안/검토용 기록을 작성하며, 실제 수정 완료를 인증하지 않습니다.
"""
from __future__ import annotations

import argparse
import collections
import csv
import io
import json
import logging
import os
import posixpath
import re
import shutil
import sys
import tempfile
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape

X = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
REL = "{http://schemas.openxmlformats.org/package/2006/relationships}"
SUPPORTED = {".json", ".jsonl", ".ndjson", ".txt", ".csv", ".tsv"}
LOG = logging.getLogger("DataGuard")


@dataclass
class ErrorItem:
    category: str
    sheet: str
    row: int
    filename: str
    error_type: str
    property: str
    rule: str
    message: str
    file_path: str = ""


@dataclass
class Evidence:
    status: str
    paths: List[str]
    values: List[Any]
    detail: str


def col_idx(address: str) -> int:
    letters = re.match(r"[A-Z]+", address)
    if not letters:
        return 0
    number = 0
    for ch in letters.group():
        number = number * 26 + ord(ch) - 64
    return number


def norm(value: Any) -> str:
    return re.sub(r"\s+", "", str(value or "")).casefold()


def name_kind(name: str) -> str:
    if "파일" in name:
        return "파일"
    if "구조" in name:
        return "구조"
    if "형식" in name:
        return "형식"
    return ""


class ExcelRead:
    """읽기 전용 OOXML 리더 (서식/수식 수정 없음)."""

    def __init__(self, path: Path):
        self.path = path
        self.z = zipfile.ZipFile(path, "r")
        if "xl/workbook.xml" not in self.z.namelist():
            raise ValueError(f"Excel .xlsx 형식이 아닙니다: {path}")
        self.strings: List[str] = []
        if "xl/sharedStrings.xml" in self.z.namelist():
            tree = ET.fromstring(self.z.read("xl/sharedStrings.xml"))
            self.strings = [
                "".join(t.text or "" for t in si.iter(X + "t"))
                for si in tree.findall(X + "si")
            ]
        work = ET.fromstring(self.z.read("xl/workbook.xml"))
        rels = ET.fromstring(self.z.read("xl/_rels/workbook.xml.rels"))
        rid_paths = {el.get("Id"): el.get("Target") for el in rels if el.get("Id")}
        self.sheets: Dict[str, str] = {}
        for el in work.findall(f"{X}sheets/{X}sheet"):
            target = rid_paths.get(el.get(R + "id"), "")
            if not target:
                continue
            if target.startswith("/"):
                target = target.lstrip("/")
            else:
                target = posixpath.normpath(posixpath.join("xl", target))
            self.sheets[el.get("name", "")] = target
        self._cache: Dict[str, Dict[int, Dict[str, Any]]] = {}

    def rows(self, sheet: str) -> Dict[int, Dict[str, Any]]:
        if sheet in self._cache:
            return self._cache[sheet]
        target = self.sheets[sheet]
        root = ET.fromstring(self.z.read(target))
        data: Dict[int, Dict[str, Any]] = {}
        for row in root.findall(f"{X}sheetData/{X}row"):
            line = int(row.get("r", "0"))
            items: Dict[str, Any] = {}
            for c in row.findall(X + "c"):
                addr = c.get("r", "")
                v = c.find(X + "v")
                inline = c.find(X + "is")
                formula = c.find(X + "f")
                if inline is not None:
                    value: Any = "".join(t.text or "" for t in inline.iter(X + "t"))
                elif v is None:
                    value = ""
                elif c.get("t") == "s":
                    try:
                        value = self.strings[int(v.text or "0")]
                    except (ValueError, IndexError):
                        value = ""
                else:
                    value = v.text or ""
                if formula is not None and not value:
                    value = "=" + (formula.text or "")
                items[addr] = value
            if items:
                data[line] = items
        self._cache[sheet] = data
        return data

    def close(self) -> None:
        self.z.close()

    def __enter__(self) -> "ExcelRead":
        return self

    def __exit__(self, *_: Any) -> None:
        self.close()


def headers_for(rows: Dict[int, Dict[str, Any]], category: str, inspection: bool) -> Optional[Tuple[int, Dict[str, int]]]:
    for row_num, data in sorted(rows.items()):
        if row_num > 40:
            break
        head = {str(v).strip().replace(" ", ""): col_idx(k)
                for k, v in data.items() if str(v).strip()}
        if "파일명" not in head:
            continue
        if inspection and not any(t in head for t in ("검사항목", "오류유형", "오류메시지")):
            continue
        if not inspection and not all(t in head for t in ("보완전", "보완후")):
            continue
        return row_num, head
    return None


def get_col(data: Dict[str, Any], idx: Optional[int]) -> str:
    if not idx:
        return ""
    for address, value in data.items():
        if col_idx(address) == idx:
            return str(value if value is not None else "").strip()
    return ""


def inspect_errors(book: ExcelRead) -> List[ErrorItem]:
    errors: List[ErrorItem] = []
    for sheet in book.sheets:
        if "오류 목록" not in sheet:
            continue
        category = name_kind(sheet)
        if not category:
            continue
        rows = book.rows(sheet)
        result = headers_for(rows, category, inspection=True)
        if not result:
            LOG.warning("검사 오류 시트에서 제목행을 찾지 못함: %s", sheet)
            continue
        header_row, cols = result
        for row_num, data in sorted(rows.items()):
            if row_num <= header_row:
                continue
            filename = get_col(data, cols.get("파일명"))
            if not filename or filename == "-":
                continue
            errors.append(ErrorItem(
                category=category, sheet=sheet, row=row_num,
                filename=filename,
                error_type=get_col(data, cols.get("검사항목") or cols.get("오류유형") or cols.get("보완항목")),
                property=get_col(data, cols.get("검사프로퍼티") or cols.get("프로퍼티")),
                rule=get_col(data, cols.get("검사규칙")),
                message=get_col(data, cols.get("오류메시지")),
                file_path=get_col(data, cols.get("파일경로")),
            ))
    return errors


def schema_rules(book: ExcelRead) -> Dict[str, Dict[str, Dict[str, str]]]:
    """규칙표 A~D의 계층 구조를 유지해 정확한 전체 경로로 색인."""
    result: Dict[str, Dict[str, Dict[str, str]]] = {}
    for name in book.sheets:
        if "구문규칙" not in name:
            continue
        source = "구축기업" if "구축기업" in name else "검사"
        stack = ["", "", "", ""]
        entries: Dict[str, Dict[str, str]] = {}
        for row_num, row in sorted(book.rows(name).items()):
            if row_num <= 2:
                continue
            parts = [get_col(row, i) for i in range(1, 5)]
            for level, part in enumerate(parts):
                if not part:
                    continue
                stack[level] = part
                for later in range(level + 1, 4):
                    stack[later] = ""
            if not any(parts):
                continue
            full = ".".join(k for k in stack if k and k not in ("{}", "[]"))
            if not full:
                continue
            entries[norm(full)] = {
                "path": full,
                "type": get_col(row, 5),
                "required": get_col(row, 6),
                "allowed": get_col(row, 7),
                "min": get_col(row, 8),
                "max": get_col(row, 9),
                "pattern": get_col(row, 10),
                "null": get_col(row, 12),
                "source": name,
            }
        result[source] = entries
    return result


def schema_find(properties: str, schemas: Dict[str, Dict[str, Dict[str, str]]]) -> Tuple[Optional[Dict[str, str]], str]:
    key = norm(re.sub(r"\[\*?\d*\]", "", properties).lstrip("$."))
    company = schemas.get("구축기업", {}).get(key)
    check = schemas.get("검사", {}).get(key)
    if company is not None and check is not None:
        compare = ("type", "required", "allowed", "min", "max", "pattern", "null")
        disagreement = [p for p in compare if norm(company.get(p)) != norm(check.get(p))]
        if disagreement:
            return None, f"구축기업·검사 구문규칙 충돌: {', '.join(disagreement)}"
    return check or company, ""


def actual_filename(raw: str) -> str:
    return Path(str(raw).replace("\\", "/")).name


def suffix_variants(raw: str) -> List[str]:
    file = actual_filename(raw)
    ext = Path(file).suffix
    stem = file[:-len(ext)] if ext else file
    core = re.sub(r"_\d+차$", "", stem, flags=re.IGNORECASE)
    options = [file, core + ext] + [f"{core}_{i}차{ext}" for i in range(1, 11)]
    return list(dict.fromkeys(v.casefold() for v in options))


class FileLocator:
    def __init__(self, data_dir: Path):
        self.data_dir = data_dir
        self.index: Dict[str, List[Path]] = collections.defaultdict(list)
        for root, _, files in os.walk(data_dir):
            for filename in files:
                path = Path(root) / filename
                if path.suffix.casefold() in SUPPORTED:
                    self.index[filename.casefold()].append(path)
        LOG.info("라벨링 파일 인덱싱: %s개", format(sum(map(len, self.index.values())), ","))

    def find(self, filename: str) -> Tuple[Optional[Path], str]:
        matched: List[Path] = []
        for key in suffix_variants(filename):
            matched.extend(self.index.get(key, []))
        distinct = list(dict.fromkeys(matched))
        if len(distinct) == 1:
            return distinct[0], "일치"
        if len(distinct) > 1:
            return None, "중복/모호한 후보: " + " | ".join(str(x) for x in distinct[:5])
        # CSV 검사결과서의 '품목_2.csv'가 실제 '품목.csv'의 2행을 뜻하는 경우.
        # 원래 파일명이 발견되지 않았을 때에만 사용하여 오매칭을 방지.
        reported = actual_filename(filename)
        stem, ext = os.path.splitext(reported)
        if ext.casefold() in (".csv", ".tsv"):
            m = re.fullmatch(r"(.+)_(\d+)", stem)
            if m and int(m.group(2)) >= 2:
                base = m.group(1) + ext
                alternatives = self.index.get(base.casefold(), [])
                alternatives += self.index.get((m.group(1) + "_1차" + ext).casefold(), [])
                alternatives = list(dict.fromkeys(alternatives))
                if len(alternatives) == 1:
                    return alternatives[0], f"CSV {m.group(2)}행 파일명 대응(원본 파일 확인 필요)"
                if len(alternatives) > 1:
                    return None, "CSV 행 번호 후보가 복수여서 중단: " + " | ".join(str(x) for x in alternatives)
        return None, "선택한 최종 라벨링 폴더에 파일 없음 (원본명 및 _N차 후보 검사)"


def path_parts(prop: str) -> List[str]:
    prop = str(prop or "").strip()
    prop = re.sub(r"^\$\.?", "", prop)
    return [x for x in re.split(r"\.(?![^\[]*\])", prop) if x]


def lookup_values(data: Any, prop: str) -> Evidence:
    if not prop:
        return Evidence("위치 불명", [], [], "검사결과서에 프로퍼티 위치가 없어 대상 속성을 특정할 수 없음")
    tokens = path_parts(prop)
    found: List[Tuple[str, Any]] = [("$", data)]
    for token in tokens:
        m = re.fullmatch(r"([^\[\]]+)?(?:\[(\*|\d+)\])?", token)
        if not m:
            return Evidence("경로 해석 불가", [], [], f"경로 토큰 해석 불가: {token}")
        key, index = m.group(1), m.group(2)
        nxt: List[Tuple[str, Any]] = []
        for parent_path, obj in found:
            candidates: List[Tuple[str, Any]] = []
            if key:
                if isinstance(obj, dict) and key in obj:
                    candidates.append((parent_path + "." + key, obj[key]))
                elif isinstance(obj, list):
                    for i, record in enumerate(obj):
                        if isinstance(record, dict) and key in record:
                            candidates.append((f"{parent_path}[{i}].{key}", record[key]))
            else:
                candidates.append((parent_path, obj))
            for cp, value in candidates:
                if index is not None:
                    if not isinstance(value, list):
                        continue
                    if index == "*":
                        nxt.extend((f"{cp}[{i}]", v) for i, v in enumerate(value))
                    elif int(index) < len(value):
                        nxt.append((f"{cp}[{index}]", value[int(index)]))
                else:
                    nxt.append((cp, value))
        found = nxt
        if not found:
            return Evidence("경로 미발견", [], [], f"현재 파일에서 '{prop}' 경로를 찾지 못함")
        if len(found) > 2000:
            return Evidence("다중값 과다", [], [], "검사 대상 경로가 2,000개를 초과하여 개별값 식별 필요")
    return Evidence("확인", [p for p, _ in found], [v for _, v in found], "")


def read_data(path: Path, prop: str, csv_row: Optional[int] = None) -> Evidence:
    try:
        if path.stat().st_size > 50 * 1024 * 1024:
            return Evidence("크기 제한", [], [], "파일 크기가 50MB 초과: 개별 검증 필요")
        ext = path.suffix.casefold()
        if ext == ".json":
            with path.open("r", encoding="utf-8-sig") as f:
                parsed = json.load(f)
            return lookup_values(parsed, prop)
        if ext in (".jsonl", ".ndjson"):
            results: List[Tuple[str, Any]] = []
            with path.open("r", encoding="utf-8-sig") as f:
                for line_no, line in enumerate(f, 1):
                    if not line.strip():
                        continue
                    item = lookup_values(json.loads(line), prop)
                    for p, val in zip(item.paths, item.values):
                        results.append((f"line {line_no}: {p}", val))
                    if len(results) > 2000:
                        return Evidence("다중값 과다", [], [], "JSONL 대상 값이 2,000개 초과")
            if not results:
                return Evidence("경로 미발견", [], [], f"JSONL 파일에서 '{prop}' 위치가 발견되지 않음")
            return Evidence("확인", [p for p, _ in results], [v for _, v in results], "")
        if ext in (".csv", ".tsv"):
            delim = "\t" if ext == ".tsv" else ","
            results = []
            with path.open("r", encoding="utf-8-sig", newline="") as f:
                reader = csv.DictReader(f, delimiter=delim)
                for rowno, record in enumerate(reader, 2):
                    if csv_row is not None and rowno != csv_row:
                        continue
                    item = lookup_values(record, prop)
                    for p, val in zip(item.paths, item.values):
                        results.append((f"CSV {rowno}행: {p}", val))
                    if len(results) > 2000:
                        return Evidence("다중값 과다", [], [], "CSV 대상 값 2,000개 초과")
            if not results:
                return Evidence("경로 미발견", [], [], f"CSV 컬럼에서 '{prop}' 위치가 발견되지 않음")
            return Evidence("확인", [p for p, _ in results], [v for _, v in results], "")
        if ext == ".txt":
            # TXT의 어떤 구간이 특정 JSON 프로퍼티인지 구분 불가능
            return Evidence("위치 불명", [], [], "TXT 원문과 검사 프로퍼티의 관계를 특정할 규칙 없음")
        return Evidence("미지원", [], [], f"지원하지 않는 확장자: {ext}")
    except (OSError, UnicodeError, ValueError, json.JSONDecodeError) as ex:
        return Evidence("읽기 오류", [], [], f"실제 파일 파싱 실패: {type(ex).__name__}: {ex}")


def brief(value: Any, limit: int = 180) -> str:
    try:
        output = json.dumps(value, ensure_ascii=False, separators=(",", ":"))
    except (TypeError, ValueError):
        output = str(value)
    return output if len(output) <= limit else output[:limit] + "…(일부 생략)"


def parsed_expected(message: str) -> Tuple[bool, Any]:
    value = str(message).strip()
    if not value:
        return False, None
    if value == "[]":
        return True, []
    if value.lower() in ("null", "none"):
        return True, None
    try:
        return True, json.loads(value)
    except ValueError:
        # 문자열 메시지는 검사 도구의 설명일 수 있어 실제값으로 확정하지 않음.
        return False, None


def extract_constraints(rule: str, schema: Optional[Dict[str, str]]) -> Dict[str, Any]:
    values: Dict[str, Any] = {}
    if schema:
        values["type"] = schema.get("type", "").lower()
        for field in ("min", "max"):
            try:
                raw = str(schema.get(field, "") or "")
                if raw:
                    values[field] = float(raw)
            except ValueError:
                pass
        if schema.get("pattern"):
            values["pattern"] = schema["pattern"]
        if schema.get("allowed"):
            raw = schema["allowed"]
            quoted = re.findall(r'"([^"]+)"', raw)
            if quoted:
                values["allowed"] = quoted
    # 검사 결과의 구체적 규칙이 우선이며, 일반 숫자 하한과 배열 길이를 분리.
    patterns = [
        ("min_items", r"최소\s*(?:인덱스|항목|배열\s*요소)\s*개수\s*[:：]?\s*(\d+)"),
        ("max_items", r"최대\s*(?:인덱스|항목|배열\s*요소)\s*개수\s*[:：]?\s*(\d+)"),
        ("min_length", r"최소\s*(?:문자열\s*)?길이\s*[:：]?\s*(\d+)"),
        ("max_length", r"최대\s*(?:문자열\s*)?길이\s*[:：]?\s*(\d+)"),
    ]
    for name, pattern in patterns:
        m = re.search(pattern, rule or "", re.I)
        if m:
            values[name] = int(m.group(1))
    if "min_items" not in values and "max_items" not in values and values.get("type") == "array":
        if "min" in values:
            values["min_items"] = int(values.pop("min"))
        if "max" in values:
            values["max_items"] = int(values.pop("max"))
    return values


def check_constraint(value: Any, constraints: Dict[str, Any]) -> Optional[bool]:
    checks: List[bool] = []
    kind = constraints.get("type", "")
    if kind == "array":
        checks.append(isinstance(value, list))
    elif kind == "string":
        checks.append(isinstance(value, str))
    elif kind in ("number", "integer"):
        checks.append(isinstance(value, (int, float)) and not isinstance(value, bool))
    elif kind == "object":
        checks.append(isinstance(value, dict))
    if "min_items" in constraints or "max_items" in constraints:
        if not isinstance(value, list):
            return False
        if "min_items" in constraints:
            checks.append(len(value) >= constraints["min_items"])
        if "max_items" in constraints:
            checks.append(len(value) <= constraints["max_items"])
    for key in ("min_length", "max_length"):
        if key in constraints:
            if not isinstance(value, str):
                return False
            checks.append(len(value) >= constraints[key] if key == "min_length" else len(value) <= constraints[key])
    if "min" in constraints or "max" in constraints:
        if not isinstance(value, (int, float)) or isinstance(value, bool):
            return False
        if "min" in constraints:
            checks.append(value >= constraints["min"])
        if "max" in constraints:
            checks.append(value <= constraints["max"])
    if "allowed" in constraints:
        checks.append(value in constraints["allowed"])
    if "pattern" in constraints:
        try:
            checks.append(isinstance(value, str) and re.fullmatch(constraints["pattern"], value) is not None)
        except re.error:
            return None
    return all(checks) if checks else None


def propose(prop: str, rule: str, schema: Optional[Dict[str, str]], constraints: Dict[str, Any]) -> str:
    details: List[str] = []
    kind = constraints.get("type", "")
    min_items = constraints.get("min_items")
    max_items = constraints.get("max_items")
    if min_items is not None:
        details.append(f"배열에 실제 근거로 확인된 항목을 최소 {min_items}개 이상 포함")
    if max_items is not None:
        details.append(f"배열 항목 수를 {max_items}개 이하로 유지")
    if "min_length" in constraints:
        details.append(f"문자열 길이를 최소 {constraints['min_length']}자 이상으로 검증")
    if "max_length" in constraints:
        details.append(f"문자열 길이를 최대 {constraints['max_length']}자 이하로 검증")
    if "min" in constraints:
        details.append(f"숫자값이 {constraints['min']:g} 이상인지 확인")
    if "max" in constraints:
        details.append(f"숫자값이 {constraints['max']:g} 이하인지 확인")
    if "allowed" in constraints:
        allowed = constraints["allowed"]
        if len(allowed) == 1:
            details.append(f"허용값이 {brief(allowed[0])}로 유일하므로 원자료 대조 후 해당 값으로 변경")
        else:
            details.append("문서상 허용값 {" + ", ".join(brief(x) for x in allowed[:8]) + "} 중 원자료에 부합하는 값 확인")
    if "pattern" in constraints:
        details.append(f"정규식 {constraints['pattern']}에 일치하도록 원자료 대조")
    if not details and kind:
        type_ko = {"array": "배열", "object": "객체", "string": "문자열", "number": "숫자", "integer": "정수"}.get(kind, kind)
        details.append(f"규칙에서 지정한 {type_ko} 형식으로 교정 필요 여부 확인")
    if not details:
        details.append(f"검사 규칙({rule or '원문 확인 필요'})에 따라 수정 방향을 담당자와 확정")
    guide = "; ".join(details)
    return f"{prop or '해당 항목'}: {guide}. 실제 원자료 확인 후 수정·재검증 필요(임의 값 생성 금지, 제안 단계)."


def reconciliation(item: ErrorItem, file: Optional[Path], missing_reason: str,
                   schemas: Dict[str, Dict[str, Dict[str, str]]]) -> Tuple[str, str, str]:
    schema, conflict = schema_find(item.property, schemas)
    snapshot = f"검사 당시 {item.property or item.error_type or '오류 항목'}: {item.message or '오류 메시지 미기재'}"
    if item.rule:
        snapshot += f" / 위반 규칙: {item.rule}"
    if file is None:
        before = snapshot + " / 현 라벨링 파일: 미확인 (" + missing_reason + ")"
        if "중복/모호" in missing_reason:
            after = "동일한 오류 파일명에 복수 후보가 있어 자동 선택 중단. 실제 적용 파일·보완차수·폴더를 담당자가 확인해야 함(미보완/검토)."
            status = "후보모호"
        else:
            after = "최종 보완 폴더에서 해당 오류 파일이 확인되지 않음. 실제 삭제·제외 여부와 승인/변경 이력 확인 필요. 파일 부재만으로 삭제 완료 또는 보완 완료를 확정할 수 없음."
            status = "미발견"
        return before, after, status
    csv_row = None
    if file.suffix.casefold() in (".csv", ".tsv"):
        reported = Path(actual_filename(item.filename)).stem
        found = re.fullmatch(r"(.+)_(\d+)", reported)
        actual_base = re.sub(r"_\d+차$", "", file.stem)
        if found and found.group(1).casefold() == actual_base.casefold():
            csv_row = int(found.group(2))
    evidence = read_data(file, item.property, csv_row=csv_row)
    if conflict:
        return snapshot + f" / 현재 파일: {file.name}", f"{conflict}. 관련 구문규칙 원문을 대조하여 담당자 승인 후 수정 방향 결정(검토 단계).", "규칙충돌"
    if evidence.status != "확인":
        return snapshot + f" / 현재 파일: {file.name} / {evidence.detail}", (
            f"현재 데이터의 실제 오류 위치를 확인할 수 없음({evidence.status}). 파일/프로퍼티/규칙 매핑을 재확인 후 수정 방향 결정(검토 단계)."
        ), "확인필요"
    # CSV/JSONL의 복수 레코드 중 오류 위치를 특정할 키가 없으면 임의 선택 금지.
    if len(evidence.values) != 1:
        views = ", ".join(f"{p}={brief(v, 60)}" for p, v in list(zip(evidence.paths, evidence.values))[:3])
        return (snapshot + f" / 현재 파일: {file.name} / 다중 위치 {len(evidence.values)}곳: {views}"), (
            "한 파일에 대상 프로퍼티가 여러 위치에 있어 검사 당시 오류 레코드를 특정할 수 없음. 행번호·고유키를 확인한 뒤 해당 위치만 수정할 것(검토 단계)."
        ), "다중위치"
    path, current = evidence.paths[0], evidence.values[0]
    before = snapshot + f" / 현재 {path} = {brief(current)} (파일: {file.name})"
    known, expected = parsed_expected(item.message)
    rules = extract_constraints(item.rule, schema)
    compliant = check_constraint(current, rules)
    if known and current != expected:
        before += " / 검사 당시 기록값과 현재 값 불일치"
        after = "검사 당시 오류값과 현재 데이터가 다름. 변경/삭제 이력과 구문규칙을 대조하여 현재 값의 적정성 재검증 필요(자동 완료 판정 금지)."
        return before, after, "기록불일치"
    if compliant is True:
        after = "현재 확인된 값은 문서에서 해석 가능한 규칙을 충족함. 검사 시점 이후 수정 여부 및 수정 근거 확인 후 담당자가 보완 완료를 판정할 것."
        return before, after, "현재규칙충족_완료미확정"
    after = propose(item.property, item.rule, schema, rules)
    if compliant is False:
        after = "현재 데이터에서 해당 규칙 위반 확인. " + after
        return before, after, "현재위반확인"
    return before, "규칙 위반 여부를 자동으로 확정할 수 없음. " + after, "규칙해석검토"


def target_rows(book: ExcelRead) -> Tuple[Dict[str, Dict[Tuple[str, str, str], List[int]]], Dict[str, int]]:
    indexed: Dict[str, Dict[Tuple[str, str, str], List[int]]] = {}
    rowcount: Dict[str, int] = {}
    for sheet in book.sheets:
        if "보완 목록" not in sheet:
            continue
        kind = name_kind(sheet)
        result = headers_for(book.rows(sheet), kind, inspection=False)
        if result is None:
            LOG.warning("보완결과서에서 제목행 찾기 실패: %s", sheet)
            continue
        header, cols = result
        if not (cols.get("보완전") and cols.get("보완후")):
            continue
        one: Dict[Tuple[str, str, str], List[int]] = collections.defaultdict(list)
        for line, data in sorted(book.rows(sheet).items()):
            if line <= header:
                continue
            name = get_col(data, cols["파일명"])
            if not name:
                continue
            typ = get_col(data, cols.get("오류유형") or cols.get("보완항목") or cols.get("검사항목"))
            prop = get_col(data, cols.get("프로퍼티") or cols.get("검사프로퍼티"))
            one[(norm(actual_filename(name)), norm(typ), norm(prop))].append(line)
        indexed[sheet] = one
        rowcount[sheet] = len(one)
    return indexed, rowcount


def locate_target(item: ErrorItem, maps: Dict[str, Dict[Tuple[str, str, str], List[int]]],
                  consumed: Dict[str, set]) -> Tuple[Optional[str], Optional[int], str]:
    candidates = [sheet for sheet in maps if name_kind(sheet) == item.category]
    if not candidates:
        return None, None, "해당 유형의 보완 목록 시트 없음"
    key = (norm(actual_filename(item.filename)), norm(item.error_type), norm(item.property))
    for sheet in candidates:
        rows = maps[sheet].get(key, [])
        for row in rows:
            if row not in consumed.setdefault(sheet, set()):
                consumed[sheet].add(row)
                return sheet, row, "일치"
    # 검사 시트의 파일 오류는 프로퍼티가 없거나 오류명칭이 다를 수 있음.
    # 파일명만 같은 복수 오류가 있으면 일대일을 확정할 수 없어 건너뜀.
    for sheet in candidates:
        choices = []
        for (filename, typ, prop), lines in maps[sheet].items():
            if filename == key[0] and ((not item.property and not prop) or not item.error_type):
                choices.extend(i for i in lines if i not in consumed.setdefault(sheet, set()))
        if len(choices) == 1:
            consumed[sheet].add(choices[0])
            return sheet, choices[0], "보조매칭"
    return None, None, "보완결과서에 정확히 대응하는 행 없음 또는 중복/불일치"


ROW_RE = re.compile(rb'(<row\b[^>]*\br="(\d+)"[^>]*>)(.*?)(</row>)', re.S)
CELL_RE = re.compile(rb'<c\b([^>]*\br="([A-Z]+\d+)"[^>]*?)(?:\s*/>|>(.*?)</c>)', re.S)


def patch_sheet_xml(data: bytes, updates: Dict[str, str]) -> Tuple[bytes, set]:
    """cell XML만 최소 치환하여 기존 스타일/규칙/다른 워크시트를 유지."""
    by_row: Dict[int, Dict[str, str]] = collections.defaultdict(dict)
    for addr, value in updates.items():
        match = re.fullmatch(r"([A-Z]+)(\d+)", addr)
        if match:
            by_row[int(match.group(2))][addr] = value
    touched = set()

    def replace_row(match: re.Match) -> bytes:
        num = int(match.group(2))
        if num not in by_row:
            return match.group(0)
        row_updates = by_row[num]
        parts: List[bytes] = []
        offset = 0
        row_body = match.group(3)
        found = set()
        for cell in CELL_RE.finditer(row_body):
            addr = cell.group(2).decode("ascii")
            if addr not in row_updates:
                continue
            original_inner = cell.group(3) or b""
            if b"<f" in original_inner:
                LOG.warning("수식 셀을 덮어쓰지 않음: %s", addr)
                continue
            attrs = cell.group(1).decode("utf-8")
            attrs = re.sub(r'\s+t="[^"]*"', "", attrs).rstrip(" /\t\r\n")
            attrs += ' t="inlineStr"'
            text = escape(row_updates[addr])
            new_cell = (f'<c{attrs}><is><t xml:space="preserve">{text}</t></is></c>').encode("utf-8")
            parts.append(row_body[offset:cell.start()])
            parts.append(new_cell)
            offset = cell.end()
            found.add(addr)
            touched.add(addr)
        parts.append(row_body[offset:])
        updated_body = b"".join(parts)
        missing = sorted(set(row_updates) - found, key=col_idx)
        if missing:
            # 없는 D/E 셀은 같은 행 안에 추가; 다른 열 값·서식은 손대지 않음.
            # 스타일은 인접 셀의 형식 번호를 참조하되, 없으면 Excel 기본 스타일 사용.
            new_cells = []
            for addr in missing:
                orig_style = b""
                for c in CELL_RE.finditer(updated_body):
                    a = c.group(2).decode("ascii")
                    if col_idx(a) == col_idx(addr) - 1:
                        style = re.search(rb'\bs="(\d+)"', c.group(1))
                        if style:
                            orig_style = b' s="' + style.group(1) + b'"'
                        break
                new_cells.append((addr, b'<c r="' + addr.encode() + b'"' + orig_style
                                  + b' t="inlineStr"><is><t xml:space="preserve">'
                                  + escape(row_updates[addr]).encode("utf-8") + b'</t></is></c>'))
                touched.add(addr)
            # 기존 셀 순서를 유지하면서 필요한 셀만 삽입
            for addr, code in new_cells:
                all_cells = list(CELL_RE.finditer(updated_body))
                right = next((c for c in all_cells if col_idx(c.group(2).decode()) > col_idx(addr)), None)
                if right:
                    updated_body = updated_body[:right.start()] + code + updated_body[right.start():]
                else:
                    last = all_cells[-1] if all_cells else None
                    point = last.end() if last else len(updated_body)
                    updated_body = updated_body[:point] + code + updated_body[point:]
        return match.group(1) + updated_body + match.group(4)

    patched = ROW_RE.sub(replace_row, data)
    return patched, touched


def write_new_workbook(draft: Path, output: Path, sheet_updates: Dict[str, Dict[str, str]],
                       sheet_paths: Dict[str, str]) -> None:
    if output.exists():
        raise FileExistsError(f"출력 파일이 이미 존재합니다. 덮어쓰지 않습니다: {output}")
    changes = {sheet_paths[name]: update for name, update in sheet_updates.items() if update}
    touched = set()
    output.parent.mkdir(parents=True, exist_ok=True)
    handle, name = tempfile.mkstemp(suffix=".xlsx", prefix="dataguard_", dir=str(output.parent))
    os.close(handle)
    tmp = Path(name)
    try:
        with zipfile.ZipFile(draft, "r") as src, zipfile.ZipFile(tmp, "w") as dst:
            for info in src.infolist():
                content = src.read(info.filename)
                if info.filename in changes:
                    content, inserted = patch_sheet_xml(content, changes[info.filename])
                    touched.update(inserted)
                dst.writestr(info, content)
        expected = {cell for d in changes.values() for cell in d}
        # 주소가 시트마다 중복되므로 총개수 기준으로 확인한다.
        expected_count = sum(len(d) for d in changes.values())
        if len(changes) > 1:
            # 위의 touched는 주소 집합: 시트별 중복 가능. 실제 값을 다시 읽어 확인.
            pass
        with ExcelRead(tmp) as checked:
            for sheet, values in sheet_updates.items():
                if not values:
                    continue
                rows = checked.rows(sheet)
                for addr, expected_value in values.items():
                    line = int(re.search(r"\d+", addr).group())
                    actual = rows.get(line, {}).get(addr)
                    if actual != expected_value:
                        raise RuntimeError(f"출력 Excel 셀 검증 실패: {sheet}!{addr}")
        with zipfile.ZipFile(tmp) as z:
            bad = z.testzip()
            if bad:
                raise RuntimeError(f"Excel ZIP 손상: {bad}")
        tmp.replace(output)
        LOG.info("새 보완결과서 저장: %s (D/E 변경 셀 %s개)", output, format(expected_count, ","))
    finally:
        if tmp.exists():
            tmp.unlink()


def write_audit(path: Path, items: List[Dict[str, str]]) -> None:
    if not items:
        return
    cols = ["검사시트", "검사행", "보완시트", "보완행", "검사파일명", "실제파일명", "오류유형", "프로퍼티", "검사규칙", "상태", "행매칭", "파일매칭", "설명"]
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=cols)
        writer.writeheader()
        writer.writerows(items)


def cli() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="DataGuard 구문오류 근거 기반 보완 전/후 작성기")
    parser.add_argument("--inspection", required=True, type=Path, help="검사결과서 XLSX")
    parser.add_argument("--data-dir", required=True, type=Path, help="현재 라벨링데이터 폴더")
    parser.add_argument("--draft", required=True, type=Path, help="기존 보완결과서 XLSX")
    parser.add_argument("--output", required=True, type=Path, help="새 출력 XLSX")
    return parser.parse_args()


def main() -> int:
    args = cli()
    out = args.output.expanduser().resolve()
    input_files = [args.inspection.expanduser().resolve(), args.draft.expanduser().resolve()]
    if not all(p.is_file() for p in input_files):
        raise FileNotFoundError("검사결과서 또는 보완결과서를 찾지 못했습니다. Gradio 임시 업로드 경로는 만료될 수 있으므로 실제 XLSX 경로를 지정하세요.")
    if not args.data_dir.is_dir():
        raise NotADirectoryError(f"라벨링 폴더를 찾지 못했습니다: {args.data_dir}")
    if out.suffix.lower() != ".xlsx":
        raise ValueError("--output 확장자는 .xlsx여야 합니다")
    if out in input_files:
        raise ValueError("출력 경로가 검사결과서/보완결과서 원본 경로와 같습니다")
    if out.exists():
        raise FileExistsError(f"출력 파일이 이미 존재합니다: {out}")
    log_path = out.with_name(out.stem + "_실행.log")
    log_path.parent.mkdir(parents=True, exist_ok=True)
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
        handlers=[logging.StreamHandler(sys.stdout), logging.FileHandler(log_path, encoding="utf-8")],
    )
    with ExcelRead(input_files[0]) as inspection, ExcelRead(input_files[1]) as draft:
        errors = inspect_errors(inspection)
        if not errors:
            raise ValueError("검사결과서에서 파일명이 포함된 오류 목록을 찾지 못했습니다")
        LOG.info("검사결과서 오류 건수: %d", len(errors))
        schema = schema_rules(inspection)
        rowmaps, _ = target_rows(draft)
        finder = FileLocator(args.data_dir)
        sheet_updates: Dict[str, Dict[str, str]] = collections.defaultdict(dict)
        used_rows: Dict[str, set] = collections.defaultdict(set)
        audit: List[Dict[str, str]] = []
        stat: collections.Counter = collections.Counter()
        for item in errors:
            sheet, row, row_reason = locate_target(item, rowmaps, used_rows)
            path, filename_reason = finder.find(item.filename)
            before, after, status = reconciliation(item, path, filename_reason, schema)
            stat[status] += 1
            if sheet is not None and row is not None:
                # 보완 전/후(D,E)만 변경. 원본 검사규칙 시트와 집계 열은 그대로 둠.
                sheet_updates[sheet][f"D{row}"] = before
                sheet_updates[sheet][f"E{row}"] = after
            else:
                LOG.warning("보완결과서 행 매칭 실패: %s / %s / %s", item.filename, item.property, row_reason)
                stat["보완행미일치"] += 1
            audit.append({
                "검사시트": item.sheet,
                "검사행": str(item.row),
                "보완시트": sheet or "",
                "보완행": str(row) if row is not None else "",
                "검사파일명": item.filename,
                "실제파일명": str(path) if path else "",
                "오류유형": item.error_type,
                "프로퍼티": item.property,
                "검사규칙": item.rule,
                "상태": status,
                "행매칭": row_reason,
                "파일매칭": filename_reason,
                "설명": after,
            })
        audit_path = out.with_name(out.stem + "_검토로그.csv")
        write_audit(audit_path, audit)
        if not sheet_updates:
            raise RuntimeError("검사 오류와 보완결과서의 행을 연결하지 못했습니다. 검토로그 CSV에서 시트명/파일명/프로퍼티를 확인하세요.")
        write_new_workbook(input_files[1], out, sheet_updates, draft.sheets)
        LOG.info("상태별 건수: %s", dict(stat))
        LOG.info("검토로그: %s", audit_path)
        LOG.warning("이 프로그램은 보완 제안과 검토 상태만 기록합니다. 실제 보완 완료 건수는 변경하지 않습니다.")
        if stat.get("보완행미일치"):
            LOG.warning("보완결과서에 연결되지 않은 검사 오류: %d건. 검토로그 필수 확인", stat["보완행미일치"])
    print(f"\n[완료] {out}")
    print(f"[근거/검토] {audit_path}")
    print(f"[실행 로그] {log_path}")
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except Exception as exc:
        logging.basicConfig(level=logging.INFO)
        LOG.exception("실행 실패: %s", exc)
        print(f"\n[실패] {type(exc).__name__}: {exc}", file=sys.stderr)
        sys.exit(1)
