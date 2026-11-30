# -*- coding: utf-8 -*-
"""⑥ 자료 수집과 연결되는 보완결과서 상태 반영기.

입력 Excel과 전달용 초안 모두 수정하지 않는다. 확인 결과는 CSV에 기록한다.
판정 근거: 사용자가 최종 보완 폴더로 지정한 위치에서 오류 파일명 및 _N차 후보의 존재 여부.
"""
from __future__ import annotations

from collections import Counter, defaultdict, deque
import csv
import os
from pathlib import Path
import tempfile

from chatgpt_material_collector import (excel_sheets, identify_columns,
    basename_from_inspection, find_match, SUPPORTED)

FIELDS = ['검사오류시트', '검사행', '보완결과시트', '파일명', '오류유형', '검사프로퍼티',
          '선택한_최종폴더_매칭상태', '보완결과서_반영상태', '보완결과서_행']


def list_all_errors(inspection, file_index):
    """수집 샘플 3개 제한과 무관하게 전체 검사 오류행을 확인한다."""
    rows = []
    for source_sheet, sheet_rows in excel_sheets(Path(inspection)):
        if '오류 목록' not in source_sheet:
            continue
        header = None
        for line, cells in sheet_rows:
            if header is None:
                candidate = identify_columns(cells)
                if 'filename' in candidate and any(k in candidate for k in ('kind', 'property', 'message')):
                    header = candidate
                continue
            name = basename_from_inspection(cells.get(header['filename'], ''))
            if Path(name).suffix.lower() not in SUPPORTED:
                continue
            found, match_status = find_match(name, file_index)
            target_sheet = source_sheet.replace('오류 목록', '보완 목록')
            rows.append({
                '검사오류시트': source_sheet, '검사행': line,
                '보완결과시트': target_sheet, '파일명': name,
                '오류유형': cells.get(header.get('kind'), ''),
                '검사프로퍼티': cells.get(header.get('property'), ''),
                '선택한_최종폴더_매칭상태': match_status,
                '보완결과서_반영상태': '대기', '보완결과서_행': '',
                '_is_missing': found is None and '미발견' in match_status,
                '_is_present': found is not None,
            })
    return rows


def _save_csv(path, records):
    path = Path(path)
    with path.open('w', newline='', encoding='utf-8-sig') as f:
        writer = csv.DictWriter(f, fieldnames=FIELDS)
        writer.writeheader()
        for record in records:
            writer.writerow({key: record.get(key, '') for key in FIELDS})


def reconcile_copied_draft(inspection, draft_copy, file_index, audit_csv,
                           missing_means_deleted=False):
    """자료 수집 단계에서는 초안을 변경하지 않고 확인 상태만 기록한다."""
    from openpyxl import load_workbook
    import re
    records = list_all_errors(inspection, file_index)
    def norm(value):
        return re.sub(r"[\s_\-]+", "", str(value or "")).casefold()
    wb = load_workbook(draft_copy, read_only=True, data_only=False)
    seen = set()
    indexes = {}
    try:
        for ws in wb.worksheets:
            rows = ws.iter_rows(values_only=True)
            for i, row in enumerate(rows, 1):
                if i > 60:
                    break
                cols = identify_columns({j: v for j, v in enumerate(row) if v is not None})
                if 'filename' not in cols:
                    continue
                if not any(norm(v) in ('보완후', '보완전', '보완후상태', '보완전상태') for v in row):
                    continue
                idx = defaultdict(list)
                for n, data in enumerate(rows, i+1):
                    col = cols['filename']
                    if col < len(data) and data[col]:
                        idx[basename_from_inspection(data[col]).casefold()].append(n)
                indexes[ws.title] = idx
                break
        for rec in records:
            target = rec['보완결과시트']
            matches = [name for name in indexes if norm(name) == norm(target)]
            if not matches:
                kind = next((k for k in ('형식', '구조', '파일') if k in target), None)
                matches = [name for name in indexes if kind and kind in name and ('보완' in name or '오류' in name)]
            if len(matches) != 1:
                status = '대상 시트 미확인/복수 후보 · 초안 유지'
            else:
                name = matches[0]
                seen.add(name)
                rec['보완결과시트'] = name
                candidates = indexes[name].get(rec['파일명'].casefold(), [])
                if len(candidates) == 1:
                    rec['보완결과서_행'] = candidates[0]
                    status = '행 확인 · 초안 유지'
                else:
                    status = '행 미확인/복수 후보 · 초안 유지'
            if rec['_is_missing']:
                status += ' / 파일 미발견 · 삭제/제외 이력 확인 필요'
            elif rec['_is_present']:
                status += ' / 파일 존재 · 실제 내용 검증 필요'
            else:
                status += ' / 파일 매칭 판정 불가'
            rec['보완결과서_반영상태'] = status
    finally:
        wb.close()
    _save_csv(audit_csv, records)
    return {'all_errors': len(records), 'missing_marked_deleted': 0,
            'actual_files_found': sum(r['_is_present'] for r in records),
            'unresolved': sum(not r['보완결과서_행'] or not r['_is_present'] for r in records),
            'sheets': len(seen)}
