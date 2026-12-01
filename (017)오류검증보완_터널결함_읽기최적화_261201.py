#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
DataGuard Agent | TTA 보완결과서 자동 검증 및 작성 스크립트
대상 사업: (017) 터널 결함 이미지 데이터셋 (1차 보완)

기능:
1. 검사결과서(--inspection)의 모든 시트(데이터 그룹 검사 종합 현황, 검사 종합 현황,
   파일 오류 목록, 구조 오류 목록, 형식 오류 목록, 구축기업/검사 구문규칙)를 분석합니다.
2. 실제 라벨링데이터 폴더(--data-dir)에서 파일명(원본 및 _1차 등 접미사 변형 포함)을 탐색하고,
   실제 JSON 필드 값과 구문규칙 시트에서 추출한 규칙을 대조합니다.
3. 보완결과서 초안(--draft)의 시트·행 순서·서식·구문규칙 원문을 유지한 채
   검증된 결과 Excel(--output)과 별도 확인 필요 항목 CSV 로그를 생성합니다.
   (원본 검사결과서, 보완결과서 초안, 라벨링데이터는 일절 수정하지 않습니다.)
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import json
import re
import sys
from collections import Counter, defaultdict
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl


# ---------------------------------------------------------------------------
# 1. 유틸리티 및 경로/프로퍼티 파서
# ---------------------------------------------------------------------------

SUFFIX_PATTERN = re.compile(r"^(?P<stem>.+?)(?P<suffix>_(?:\d+차|수정\d*|보완\d*|final|rev\d*))$", re.IGNORECASE)
PROP_TOKEN_PATTERN = re.compile(r"([^\.\[\]]+)|\[(\d+)\]")


def normalize_text(val: Any) -> str:
    if val is None:
        return ""
    return str(val).strip()


def split_stem_and_suffix(filename: str) -> Tuple[str, str, str]:
    """파일명을 (기본이름, 접미사, 확장자)로 분리합니다. 예: image01_1차.json -> ('image01', '_1차', '.json')"""
    p = Path(filename)
    ext = p.suffix
    raw_stem = p.stem
    m = SUFFIX_PATTERN.match(raw_stem)
    if m:
        return m.group("stem"), m.group("suffix"), ext
    return raw_stem, "", ext


def get_by_property_path(data: Any, prop_path: str) -> Tuple[bool, Any]:
    """
    'annotations[27].category_name' 또는 'images[0].file_name' 같은 경로로 JSON 값을 조회합니다.
    반환: (경로 존재 여부, 실제 값)
    """
    if not prop_path:
        return False, None
    cur = data
    tokens = PROP_TOKEN_PATTERN.findall(prop_path.strip())
    if not tokens:
        return False, None

    for key, idx_str in tokens:
        if key:
            if isinstance(cur, dict) and key in cur:
                cur = cur[key]
            else:
                return False, None
        elif idx_str != "":
            idx = int(idx_str)
            if isinstance(cur, list) and 0 <= idx < len(cur):
                cur = cur[idx]
            else:
                return False, None
    return True, cur


def parse_valid_values_from_rule(rule_text: str) -> List[str]:
    """
    '유효값: 균열, 망상균열, ...' 또는 '"균열", "망상균열", ...' 형태의 규칙 문자열에서 허용 값 목록을 추출합니다.
    """
    txt = normalize_text(rule_text)
    if not txt:
        return []
    if txt.startswith("유효값:"):
        txt = txt.split(":", 1)[1].strip()
    parts = [p.strip().strip('"').strip("'") for p in txt.split(",")]
    return [p for p in parts if p]


# ---------------------------------------------------------------------------
# 2. 검사결과서 분석 (모든 시트 및 구문규칙 추출)
# ---------------------------------------------------------------------------

def extract_syntax_rules(wb: openpyxl.Workbook, sheet_name: str) -> Dict[str, Dict[str, Any]]:
    """
    '구축기업 구문규칙' 또는 '검사 구문규칙' 시트에서 계층 경로별 규칙 정보를 동적으로 추출합니다.
    """
    rules: Dict[str, Dict[str, Any]] = {}
    if sheet_name not in wb.sheetnames:
        return rules

    ws = wb[sheet_name]
    # 2행이 헤더: 1, 2, 3, 4, 타입, 필수여부, 유효값, 최소값, 최대값, 패턴, 기타, null 허용여부, 설명, 비고
    header_row = 2
    headers = [normalize_text(ws.cell(header_row, c).value) for c in range(1, ws.max_column + 1)]
    col_map = {h: idx + 1 for idx, h in enumerate(headers) if h}

    levels = ["", "", "", ""]
    for r in range(header_row + 1, ws.max_row + 1):
        lvl_vals = [normalize_text(ws.cell(r, c).value) for c in range(1, 5)]
        if not any(lvl_vals) and not any(
            normalize_text(ws.cell(r, c).value) for c in range(5, ws.max_column + 1)
        ):
            continue

        for depth in range(4):
            if lvl_vals[depth]:
                levels[depth] = lvl_vals[depth]
                for d_clear in range(depth + 1, 4):
                    levels[d_clear] = ""

        # 경로 조립 (예: annotations -> {} -> category_name => annotations[*].category_name)
        path_parts: List[str] = []
        for token in levels:
            if not token:
                continue
            if token == "{}":
                if path_parts:
                    path_parts[-1] = f"{path_parts[-1]}[*]"
            elif token == "$value$":
                if path_parts:
                    path_parts[-1] = f"{path_parts[-1]}[*]"
            else:
                path_parts.append(token)
        canonical_path = ".".join(path_parts)
        if not canonical_path:
            continue

        def cell_val(col_name: str) -> str:
            c_idx = col_map.get(col_name)
            return normalize_text(ws.cell(r, c_idx).value) if c_idx else ""

        valid_raw = cell_val("유효값")
        rules[canonical_path] = {
            "path": canonical_path,
            "type": cell_val("타입"),
            "required": cell_val("필수여부"),
            "valid_raw": valid_raw,
            "valid_list": parse_valid_values_from_rule(valid_raw),
            "min": cell_val("최소값"),
            "max": cell_val("최대값"),
            "pattern": cell_val("패턴"),
            "nullable": cell_val("null 허용여부"),
            "description": cell_val("설명"),
            "note": cell_val("비고"),
        }
    return rules


def canonicalize_property(prop_path: str) -> str:
    """'annotations[27].category_name' -> 'annotations[*].category_name'"""
    return re.sub(r"\[\d+\]", "[*]", prop_path.strip())


def analyze_inspection_workbook(inspection_path: Path) -> Dict[str, Any]:
    """검사결과서의 모든 시트를 읽고 종합 현황, 구문규칙, 오류 목록을 구조화합니다."""
    wb = openpyxl.load_workbook(inspection_path, read_only=False, data_only=True)
    sheetnames = wb.sheetnames

    # 1) 데이터 그룹 검사 종합 현황 및 검사 종합 현황 파싱
    group_summary: List[Dict[str, Any]] = []
    if "데이터 그룹 검사 종합 현황" in sheetnames:
        ws = wb["데이터 그룹 검사 종합 현황"]
        current_group = ""
        for r in range(1, ws.max_row + 1):
            c1 = normalize_text(ws.cell(r, 1).value)
            if c1 and c1 not in ("데이터 그룹 검사 종합 현황", "구분"):
                current_group = c1
            elif c1 in ("구조 오류(파일)", "구조 오류(항목)", "형식 오류"):
                group_summary.append({
                    "그룹": current_group,
                    "구분": c1,
                    "정확도": ws.cell(r, 2).value,
                    "오류 건수": ws.cell(r, 4).value,
                    "전체 건수": ws.cell(r, 6).value,
                })

    overall_summary: List[Dict[str, Any]] = []
    dataset_name = ""
    inspection_period = ""
    if "검사 종합 현황" in sheetnames:
        ws = wb["검사 종합 현황"]
        for r in range(1, ws.max_row + 1):
            c1 = normalize_text(ws.cell(r, 1).value)
            c2 = normalize_text(ws.cell(r, 2).value)
            if c1 == "데이터명":
                dataset_name = c2
            elif c1 == "검사기간":
                inspection_period = c2
            elif c1 in ("구조 오류(파일)", "구조 오류(항목)", "형식 오류"):
                overall_summary.append({
                    "구분": c1,
                    "정확도": ws.cell(r, 2).value,
                    "오류 건수": ws.cell(r, 4).value,
                    "전체 건수": ws.cell(r, 6).value,
                })

    # 2) 구문규칙 추출
    company_rules = extract_syntax_rules(wb, "구축기업 구문규칙")
    inspection_rules = extract_syntax_rules(wb, "검사 구문규칙")

    # 3) 파일 오류 목록
    file_errors: List[Dict[str, Any]] = []
    if "파일 오류 목록" in sheetnames:
        ws = wb["파일 오류 목록"]
        for r in range(2, ws.max_row + 1):
            vals = [normalize_text(ws.cell(r, c).value) for c in range(1, 5)]
            if any(vals):
                file_errors.append({
                    "row": r,
                    "file_path": vals[0],
                    "file_name": vals[1],
                    "check_item": vals[2],
                    "error_msg": vals[3],
                })

    # 4) 구조 오류 목록
    struct_errors: List[Dict[str, Any]] = []
    if "구조 오류 목록" in sheetnames:
        ws = wb["구조 오류 목록"]
        # 헤더 위치 탐색 ('파일명', '검사 항목', '오류 메시지')
        start_r = 5
        for r in range(1, min(15, ws.max_row + 1)):
            if normalize_text(ws.cell(r, 1).value) == "파일명":
                start_r = r + 1
                break
        for r in range(start_r, ws.max_row + 1):
            vals = [normalize_text(ws.cell(r, c).value) for c in range(1, 4)]
            if any(vals):
                struct_errors.append({
                    "row": r,
                    "file_name": vals[0],
                    "check_item": vals[1],
                    "error_msg": vals[2],
                })

    # 5) 형식 오류 목록
    format_errors: List[Dict[str, Any]] = []
    if "형식 오류 목록" in sheetnames:
        ws = wb["형식 오류 목록"]
        start_r = 6
        for r in range(1, min(15, ws.max_row + 1)):
            if normalize_text(ws.cell(r, 1).value) == "파일명":
                start_r = r + 1
                break
        for r in range(start_r, ws.max_row + 1):
            row_vals = [ws.cell(r, c).value for c in range(1, 6)]
            if not any(v is not None and str(v).strip() != "" for v in row_vals):
                continue
            format_errors.append({
                "row": r,
                "file_name": normalize_text(row_vals[0]),
                "check_item": normalize_text(row_vals[1]),
                "check_rule": normalize_text(row_vals[2]),
                "check_prop": normalize_text(row_vals[3]),
                "error_msg": normalize_text(row_vals[4]),
            })

    wb.close()
    return {
        "sheets": sheetnames,
        "dataset_name": dataset_name,
        "inspection_period": inspection_period,
        "group_summary": group_summary,
        "overall_summary": overall_summary,
        "company_rules": company_rules,
        "inspection_rules": inspection_rules,
        "file_errors": file_errors,
        "struct_errors": struct_errors,
        "format_errors": format_errors,
    }


# ---------------------------------------------------------------------------
# 3. 실제 라벨링데이터 인덱싱 및 검증
# ---------------------------------------------------------------------------

class LabelingDataIndex:
    """
    라벨링데이터 디렉터리 전체를 한 번 스캔하여 빠른 검색을 지원합니다.
    - 정확히 일치하는 파일명(exact)
    - 접미사(_1차, _2차 등)가 추가되거나 제거된 동일 기본 스템(stem) 후보군
    """

    def __init__(self, data_dir: Path):
        self.data_dir = data_dir
        self.exact_map: Dict[str, List[Path]] = defaultdict(list)
        self.stem_map: Dict[Tuple[str, str], List[Tuple[Path, str]]] = defaultdict(list)
        self.total_files = 0
        self._json_cache: Dict[Path, Any] = {}
        self._build()

    def _build(self) -> None:
        if not self.data_dir.exists() or not self.data_dir.is_dir():
            raise FileNotFoundError(f"라벨링데이터 폴더를 찾을 수 없습니다: {self.data_dir}")

        for p in self.data_dir.rglob("*"):
            if not p.is_file():
                continue
            self.total_files += 1
            fname = p.name
            self.exact_map[fname].append(p)
            base_stem, suffix, ext = split_stem_and_suffix(fname)
            self.stem_map[(base_stem, ext.lower())].append((p, suffix))

    def find_file(self, target_filename: str) -> Dict[str, Any]:
        """
        검사결과서에 기재된 파일명으로 실제 파일을 검색합니다.
        접미사(_1차 등) 유무를 구분하여 상태를 반환합니다.
        """
        target_name = Path(target_filename).name
        exact_hits = self.exact_map.get(target_name, [])
        if len(exact_hits) == 1:
            return {
                "status": "원본파일명 정확히 일치",
                "matched_path": exact_hits[0],
                "rel_path": str(exact_hits[0].relative_to(self.data_dir)),
                "suffix_note": "",
                "candidates": [str(exact_hits[0].relative_to(self.data_dir))],
            }
        if len(exact_hits) > 1:
            rels = [str(p.relative_to(self.data_dir)) for p in exact_hits]
            return {
                "status": "동일 파일명 중복 발견",
                "matched_path": exact_hits[0],
                "rel_path": rels[0],
                "suffix_note": f"중복 {len(exact_hits)}건",
                "candidates": rels,
            }

        # 정확 일치가 없으면 기본 스템 + 확장자로 접미사(_1차 등) 변형 파일 탐색
        base_stem, target_suffix, ext = split_stem_and_suffix(target_name)
        stem_hits = self.stem_map.get((base_stem, ext.lower()), [])
        if stem_hits:
            # 접미사가 있는 파일(예: _1차) 우선 정렬
            stem_hits_sorted = sorted(stem_hits, key=lambda x: (x[1] == "", x[1], str(x[0])))
            best_path, found_suffix = stem_hits_sorted[0]
            rels = [str(p.relative_to(self.data_dir)) for p, _ in stem_hits_sorted]
            suffix_desc = found_suffix if found_suffix else "(접미사 없음)"
            return {
                "status": f"접미사 변형 파일 일치({suffix_desc})",
                "matched_path": best_path,
                "rel_path": str(best_path.relative_to(self.data_dir)),
                "suffix_note": f"원본명 '{target_name}' 대신 '{best_path.name}' 확인",
                "candidates": rels,
            }

        return {
            "status": "미발견",
            "matched_path": None,
            "rel_path": "",
            "suffix_note": "",
            "candidates": [],
        }

    def read_json(self, file_path: Path) -> Tuple[Optional[Any], Optional[str]]:
        if file_path in self._json_cache:
            return self._json_cache[file_path], None
        try:
            with file_path.open("r", encoding="utf-8-sig") as f:
                obj = json.load(f)
            # 메모리 절약을 위해 캐시 크기 제한
            if len(self._json_cache) > 2000:
                self._json_cache.clear()
            self._json_cache[file_path] = obj
            return obj, None
        except Exception as exc:
            return None, f"{type(exc).__name__}: {exc}"


def evaluate_rule_against_value(
    check_item: str,
    check_rule: str,
    rule_meta: Optional[Dict[str, Any]],
    actual_value: Any,
    exists: bool,
    recorded_error_msg: str,
) -> Dict[str, Any]:
    """
    실제 JSON에서 읽은 값(actual_value)을 구문규칙과 대조하여
    현재 보완(규칙 충족) 여부와 보완 전/후 문구를 생성합니다.
    """
    # 유효값 목록 확보 (검사결과서 오류행 규칙 우선, 없으면 구문규칙 시트 참조)
    valid_values = parse_valid_values_from_rule(check_rule)
    if not valid_values and rule_meta:
        valid_values = rule_meta.get("valid_list", [])

    rule_display = check_rule or (rule_meta.get("valid_raw", "") if rule_meta else "")

    if not exists:
        return {
            "is_fixed": False,
            "actual_display": "(프로퍼티 미존재)",
            "status_code": "프로퍼티 누락",
            "before_text": (
                f"검사 당시 오류값: {recorded_error_msg} / "
                f"현재 실제 파일 상태: 해당 프로퍼티 없음 / 위반 규칙: {rule_display}"
            ),
            "after_text": (
                f"구문규칙({rule_display})에 따라 누락된 프로퍼티를 추가하고 유효값을 기입해야 함 (확인 필요)"
            ),
            "remark": "미보완 · 프로퍼티 누락 확인 필요",
        }

    actual_str = "null" if actual_value is None else str(actual_value)

    # 1) 유효값(enum/valid value) 규칙 검증
    if valid_values:
        if actual_value is not None and str(actual_value) in valid_values:
            return {
                "is_fixed": True,
                "actual_display": actual_str,
                "status_code": "보완 완료(규칙 충족)",
                "before_text": (
                    f"검사 당시 오류값: {recorded_error_msg} / 위반 규칙: {rule_display}"
                ),
                "after_text": (
                    f"구문규칙 허용 유효값('{actual_str}')으로 보완 완료 확인"
                ),
                "remark": "보완 완료 · 실제 데이터 규칙 충족 확인",
            }
        else:
            # 규칙 내 허용값만 안내 (임의 추정 치환 금지)
            rule_note = rule_meta.get("note", "") if rule_meta else ""
            note_suffix = f" [규칙 비고: {rule_note}]" if rule_note else ""
            return {
                "is_fixed": False,
                "actual_display": actual_str,
                "status_code": "미보완(규칙 위반 지속)",
                "before_text": (
                    f"검사 당시 오류값: {recorded_error_msg} / "
                    f"현재 실제값: {actual_str} / 위반 규칙: {rule_display}"
                ),
                "after_text": (
                    f"현재값('{actual_str}')은 구문규칙 허용 유효값({', '.join(valid_values)})에 포함되지 않으므로 "
                    f"구문규칙에 정의된 유효값 중 하나로 수정 필요{note_suffix}"
                ),
                "remark": "미보완 · 실제 데이터 미수정",
            }

    # 2) 타입/필수/null/범위/패턴 등 기타 규칙 검증
    if rule_meta:
        nullable = rule_meta.get("nullable", "")
        if actual_value is None and nullable == "N":
            return {
                "is_fixed": False,
                "actual_display": "null",
                "status_code": "미보완(null 불가 위반)",
                "before_text": f"검사 당시: {recorded_error_msg} / 현재 실제값: null / 위반 규칙: {rule_display}",
                "after_text": f"구문규칙상 null 허용여부가 'N'이므로 유효한 {rule_meta.get('type', '값')} 입력 필요",
                "remark": "미보완 · null 허용 불가 위반",
            }

        pattern = rule_meta.get("pattern", "")
        if pattern and actual_value is not None:
            if re.fullmatch(pattern, str(actual_value)):
                return {
                    "is_fixed": True,
                    "actual_display": actual_str,
                    "status_code": "보완 완료(패턴 충족)",
                    "before_text": f"검사 당시: {recorded_error_msg} / 위반 규칙: 패턴({pattern})",
                    "after_text": f"구문규칙 정규식 패턴('{pattern}')에 부합하는 값('{actual_str}')으로 보완 확인",
                    "remark": "보완 완료 · 패턴 규칙 충족",
                }
            return {
                "is_fixed": False,
                "actual_display": actual_str,
                "status_code": "미보완(패턴 위반)",
                "before_text": f"검사 당시: {recorded_error_msg} / 현재 실제값: {actual_str} / 위반 규칙: 패턴({pattern})",
                "after_text": f"구문규칙 정규식 패턴('{pattern}')에 맞도록 수정 필요",
                "remark": "미보완 · 패턴 불일치",
            }

    # 규칙 자동 판정이 불가능한 경우 추정하지 않고 확인 필요로 분류
    return {
        "is_fixed": False,
        "actual_display": actual_str,
        "status_code": "수동 확인 필요",
        "before_text": f"검사 당시: {recorded_error_msg} / 현재 실제값: {actual_str} / 규칙: {rule_display}",
        "after_text": f"구문규칙({rule_display}) 기준 담당자 육안 확인 및 수정 필요",
        "remark": "확인 필요 · 자동 판정 제외 항목",
    }


# ---------------------------------------------------------------------------
# 4. 보완결과서 반영 및 로그 생성
# ---------------------------------------------------------------------------

def update_draft_workbook(
    draft_path: Path,
    output_excel_path: Path,
    inspection_info: Dict[str, Any],
    data_index: LabelingDataIndex,
) -> Tuple[Dict[str, int], List[Dict[str, Any]]]:
    """
    보완결과서 초안(--draft)을 불러와 서식과 시트 구조를 유지한 채 검증 결과를 기록하고,
    새 경로(--output)에 저장합니다.
    """
    wb = openpyxl.load_workbook(draft_path)
    today_str = dt.date.today().strftime("%Y-%m-%d")

    stats = Counter()
    review_logs: List[Dict[str, Any]] = []

    # 형식 오류 검증 및 '1. 형식 보완 목록' 반영
    fmt_sheet_name = "1. 형식 보완 목록"
    if fmt_sheet_name not in wb.sheetnames:
        raise ValueError(f"보완결과서 초안에 '{fmt_sheet_name}' 시트가 존재하지 않습니다.")

    ws_fmt = wb[fmt_sheet_name]

    # 초안 시트의 데이터 행 매핑: (파일명, 프로퍼티) -> 큐(행 번호 목록)
    draft_row_lookup: Dict[Tuple[str, str], List[int]] = defaultdict(list)
    for r in range(6, ws_fmt.max_row + 1):
        f_name = normalize_text(ws_fmt.cell(r, 1).value)
        p_name = normalize_text(ws_fmt.cell(r, 3).value)
        if f_name or p_name:
            draft_row_lookup[(f_name, p_name)].append(r)

    item_fixed_counts: Counter = Counter()
    item_total_counts: Counter = Counter()

    for err in inspection_info["format_errors"]:
        fname = err["file_name"]
        check_item = err["check_item"]
        check_rule = err["check_rule"]
        check_prop = err["check_prop"]
        recorded_msg = err["error_msg"]

        item_total_counts[check_item] += 1
        stats["전체_형식오류_건수"] += 1

        # 매칭되는 보완결과서 행 찾기 (순서 보존)
        candidate_rows = draft_row_lookup.get((fname, check_prop), [])
        target_row = candidate_rows.pop(0) if candidate_rows else None

        # 실제 라벨링 파일 검색
        match_res = data_index.find_file(fname)
        match_status = match_res["status"]

        if match_status == "미발견":
            stats["미발견_파일_건수"] += 1
            before_text = (
                f"검사 당시 {check_prop} = {recorded_msg} / "
                f"현재 실제 파일 상태: 라벨링 폴더 내 미발견 / 위반 규칙: {check_rule}"
            )
            after_text = (
                f"파일('{fname}') 미발견 — 구축 과정 중 삭제·제외 이력 확인 필요 "
                f"(존재 파일인 경우 구문규칙 [{check_rule}]에 맞춰 수정)"
            )
            remark_text = "미발견 · 삭제·제외 이력 확인 대상"
            is_fixed = False
            actual_val_disp = "(파일 미발견)"
            rel_path = ""
        else:
            matched_path: Path = match_res["matched_path"]
            rel_path = match_res["rel_path"]
            if match_status.startswith("접미사"):
                stats["접미사변형_일치_건수"] += 1
            elif match_status == "동일 파일명 중복 발견":
                stats["중복파일명_건수"] += 1
            else:
                stats["원본파일명_일치_건수"] += 1

            json_obj, json_err = data_index.read_json(matched_path)
            if json_err is not None:
                stats["JSON_파싱오류_건수"] += 1
                before_text = f"검사 당시 {check_prop} = {recorded_msg} / 파일 읽기 오류({json_err})"
                after_text = f"손상된 JSON 구조 복구 후 구문규칙({check_rule}) 준수 여부 확인 필요"
                remark_text = "확인 필요 · JSON 파싱 실패"
                is_fixed = False
                actual_val_disp = f"(파싱 오류: {json_err})"
            else:
                canon_prop = canonicalize_property(check_prop)
                rule_meta = (
                    inspection_info["inspection_rules"].get(canon_prop)
                    or inspection_info["company_rules"].get(canon_prop)
                )
                exists, actual_val = get_by_property_path(json_obj, check_prop)
                eval_res = evaluate_rule_against_value(
                    check_item=check_item,
                    check_rule=check_rule,
                    rule_meta=rule_meta,
                    actual_value=actual_val,
                    exists=exists,
                    recorded_error_msg=recorded_msg,
                )
                is_fixed = eval_res["is_fixed"]
                actual_val_disp = eval_res["actual_display"]
                before_text = eval_res["before_text"]
                after_text = eval_res["after_text"]
                remark_text = eval_res["remark"]
                if match_res["suffix_note"]:
                    remark_text = f"{remark_text} ({match_res['suffix_note']})"

                if is_fixed:
                    stats["보완완료_확인_건수"] += 1
                    item_fixed_counts[check_item] += 1
                else:
                    stats["미보완_확인필요_건수"] += 1

        # 보완결과서 행 업데이트 (서식 유지)
        if target_row is not None:
            ws_fmt.cell(target_row, 4).value = before_text
            ws_fmt.cell(target_row, 5).value = after_text
            ws_fmt.cell(target_row, 6).value = remark_text

        # 보완 완료가 아닌 항목은 확인 필요 로그에 기록
        if not is_fixed:
            review_logs.append({
                "검사오류시트": "형식 오류 목록",
                "검사결과서_행": err["row"],
                "보완결과서_행": target_row if target_row is not None else "",
                "파일명": fname,
                "매칭상태": match_status,
                "실제파일_상대경로": rel_path,
                "오류유형": check_item,
                "검사프로퍼티": check_prop,
                "검사당시_오류값": recorded_msg,
                "현재_실제값": actual_val_disp,
                "적용_구문규칙": check_rule,
                "조치분류": remark_text,
                "후보파일목록": " | ".join(match_res["candidates"]),
            })

    # '1. 형식 보완 목록' 상단 집계 테이블 (3행~) 갱신
    for r in range(3, 6):
        err_type_cell = normalize_text(ws_fmt.cell(r, 1).value)
        if err_type_cell and err_type_cell in item_total_counts:
            ws_fmt.cell(r, 2).value = item_total_counts[err_type_cell]
            ws_fmt.cell(r, 3).value = item_fixed_counts[err_type_cell]

    fixed_format_total = stats["보완완료_확인_건수"]
    unfixed_format_total = stats["전체_형식오류_건수"] - fixed_format_total

    # '데이터 그룹 보완 종합 현황' 시트 갱신
    if "데이터 그룹 보완 종합 현황" in wb.sheetnames:
        ws_grp = wb["데이터 그룹 보완 종합 현황"]
        for r in range(1, ws_grp.max_row + 1):
            c3 = normalize_text(ws_grp.cell(r, 3).value)
            if "보완기준일" in c3:
                ws_grp.cell(r, 3).value = (
                    f"보완기준일: {today_str} / 1차 보완(실제 데이터 검증 반영 · "
                    f"보완완료 {fixed_format_total:,}건 / 미보완 {unfixed_format_total:,}건)"
                )
            c1 = normalize_text(ws_grp.cell(r, 1).value)
            if c1 == "형식 오류":
                ws_grp.cell(r, 6).value = fixed_format_total

    # '1. 보완 종합 현황' 시트 갱신
    if "1. 보완 종합 현황" in wb.sheetnames:
        ws_sum = wb["1. 보완 종합 현황"]
        for r in range(1, ws_sum.max_row + 1):
            c1 = normalize_text(ws_sum.cell(r, 1).value)
            if c1 == "보완기간 / 보완단계":
                ws_sum.cell(r, 2).value = f"{today_str} / 1차 보완(실제 라벨링데이터 검증 완료)"
            elif c1 == "형식 오류":
                ws_sum.cell(r, 6).value = fixed_format_total
                ws_sum.cell(r, 7).value = (
                    f"실제 데이터 {data_index.total_files:,}건 대조 완료 · "
                    f"보완완료 {fixed_format_total:,}건 / 미보완·확인필요 {unfixed_format_total:,}건 "
                    f"(미발견 {stats['미발견_파일_건수']:,}건)"
                )

    output_excel_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_excel_path)
    wb.close()
    return dict(stats), review_logs


def save_review_log_csv(log_path: Path, review_logs: List[Dict[str, Any]]) -> None:
    log_path.parent.mkdir(parents=True, exist_ok=True)
    fieldnames = [
        "검사오류시트",
        "검사결과서_행",
        "보완결과서_행",
        "파일명",
        "매칭상태",
        "실제파일_상대경로",
        "오류유형",
        "검사프로퍼티",
        "검사당시_오류값",
        "현재_실제값",
        "적용_구문규칙",
        "조치분류",
        "후보파일목록",
    ]
    with log_path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(review_logs)


# ---------------------------------------------------------------------------
# 5. CLI 엔트리포인트
# ---------------------------------------------------------------------------

def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="(017) 터널 결함 이미지 데이터셋 — 실제 라벨링데이터 검증 및 보완결과서 작성"
    )
    parser.add_argument(
        "--inspection",
        required=True,
        type=Path,
        help="검사결과서 Excel 경로 (.xlsx)",
    )
    parser.add_argument(
        "--data-dir",
        required=True,
        type=Path,
        help="실제 라벨링데이터 루트 폴더 경로",
    )
    parser.add_argument(
        "--draft",
        required=True,
        type=Path,
        help="보완결과서 초안 Excel 경로 (.xlsx)",
    )
    parser.add_argument(
        "--output",
        required=True,
        type=Path,
        help="검증 결과가 반영된 보완결과서 출력 Excel 경로 (.xlsx)",
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()

    inspection_path = args.inspection.resolve()
    data_dir = args.data_dir.resolve()
    draft_path = args.draft.resolve()
    output_path = args.output.resolve()

    if not inspection_path.is_file():
        print(f"[오류] 검사결과서 파일을 찾을 수 없습니다: {inspection_path}", file=sys.stderr)
        return 1
    if not draft_path.is_file():
        print(f"[오류] 보완결과서 초안 파일을 찾을 수 없습니다: {draft_path}", file=sys.stderr)
        return 1
    if not data_dir.is_dir():
        print(f"[오류] 라벨링데이터 폴더를 찾을 수 없습니다: {data_dir}", file=sys.stderr)
        return 1

    # 원본 보호 검증: 출력 경로가 원본 입력 파일과 동일하면 차단
    if output_path in {inspection_path, draft_path}:
        print("[오류] --output 경로는 원본 검사결과서 또는 보완결과서 초안과 달라야 합니다.", file=sys.stderr)
        return 1

    print(f"[1/4] 검사결과서 분석 중: {inspection_path.name}")
    inspection_info = analyze_inspection_workbook(inspection_path)
    print(f"      - 데이터명: {inspection_info['dataset_name'] or '(미표기)'}")
    print(f"      - 시트 목록: {', '.join(inspection_info['sheets'])}")
    print(
        f"      - 오류 집계: 파일 오류 {len(inspection_info['file_errors']):,}건, "
        f"구조 오류 {len(inspection_info['struct_errors']):,}건, "
        f"형식 오류 {len(inspection_info['format_errors']):,}건"
    )

    print(f"[2/4] 실제 라벨링데이터 인덱싱 중: {data_dir}")
    data_index = LabelingDataIndex(data_dir)
    print(f"      - 탐색된 전체 파일 수: {data_index.total_files:,}개")

    print(f"[3/4] 보완결과서 초안 검증 및 결과 작성 중: {draft_path.name}")
    stats, review_logs = update_draft_workbook(
        draft_path=draft_path,
        output_excel_path=output_path,
        inspection_info=inspection_info,
        data_index=data_index,
    )

    log_csv_path = output_path.with_name(f"{output_path.stem}_확인필요로그.csv")
    save_review_log_csv(log_csv_path, review_logs)

    print("[4/4] 처리 완료")
    print(f"      - 검증 결과 보완결과서: {output_path}")
    print(f"      - 확인 필요 항목 로그 : {log_csv_path} ({len(review_logs):,}건)")
    print("      - 상세 통계:")
    for k, v in sorted(stats.items()):
        print(f"        * {k}: {v:,}건")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())