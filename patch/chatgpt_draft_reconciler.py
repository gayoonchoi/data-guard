# -*- coding: utf-8 -*-
"""⑥ 자료 수집과 연결되는 보완결과서 상태 반영기.

입력 Excel은 절대 수정하지 않는다. ⑥의 전달용 폴더로 이미 복사된 초안만 변경.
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
                           missing_means_deleted=True):
    """완료 증빙을 생성하는 것이 아니라 사용자 지정 최종 폴더의 부재 처리 기준을 적용한다.

    artifact_tool 설치 필요. 완료 집계 및 검사 당시의 형식 오류수는 수정하지 않는다.
    """
    from artifact_tool import Blob, SpreadsheetFile

    records = list_all_errors(inspection, file_index)
    draft_copy = Path(draft_copy)
    wb = SpreadsheetFile.import_xlsx(Blob.load(str(draft_copy)))
    groups = defaultdict(lambda: defaultdict(deque))
    for entry in records:
        groups[entry['보완결과시트']][entry['파일명'].casefold()].append(entry)
    updated = 0
    seen_sheets = 0
    for sheet_name, files in groups.items():
        try:
            sheet = wb.worksheets.get_item(sheet_name)
        except (KeyError, ValueError) as e:
            raise ValueError(f'보완결과서 필수 시트가 없습니다: {sheet_name}') from e
        head_rows = sheet.get_range('A1:F40').values
        header_at = next((i + 1 for i, row in enumerate(head_rows)
                          if len(row) >= 5 and str(row[0]).strip() == '파일명'
                          and str(row[4]).strip() == '보완 후'), None)
        if header_at is None:
            raise ValueError(f'파일명(A열)·보완 후(E열) 헤더 확인 실패: {sheet_name}')
        count = sum(map(len, files.values()))
        last = header_at + count + 15
        data = sheet.get_range(f'A{header_at+1}:F{last}').values
        e_f_changes = []
        for relative_i, cells in enumerate(data):
            if not cells or not cells[0]:
                continue
            queue = files.get(str(cells[0]).strip().casefold())
            if not queue:
                continue
            # 동일 파일명이 2개 이상 오류행에 있는 경우에도 입력 순서대로만 대응한다.
            rec = queue.popleft()
            row_num = header_at + 1 + relative_i
            rec['보완결과서_행'] = row_num
            if rec['_is_missing'] and missing_means_deleted:
                e_f_changes.append((row_num,
                  '오류가 있는 데이터 삭제',
                  '선택한 최종 보완 폴더에서 해당 오류 파일 미발견 · 삭제/제외 처리 기준 적용 (삭제 이력은 별도 확인)'))
                rec['보완결과서_반영상태'] = '보완 후: 오류가 있는 데이터 삭제'
                updated += 1
            elif rec['_is_present']:
                rec['보완결과서_반영상태'] = '파일 존재 · 실제 내용 검증 필요(기존 초안 유지)'
            else:
                rec['보완결과서_반영상태'] = '후보 중복/판정 불가 · 기존 초안 유지'
        remaining = [(name, len(q)) for name, q in files.items() if q]
        if remaining:
            raise ValueError(f'{sheet_name}에서 검사결과서 파일명과 초안의 행 매칭 실패: {remaining[:4]}')
        # 초안의 기존 D열(보완 전)과 파일명·기타 열을 그대로 보존한다.
        for rowno, after, note in e_f_changes:
            sheet.get_range(f'E{rowno}:F{rowno}').values = [[after, note]]
        seen_sheets += 1
    # 원본 초안 자체는 원래 보관 위치에서 절대 덮어쓰지 않는다.
    fd, temp_name = tempfile.mkstemp(prefix='dataguard_review_', suffix='.xlsx', dir=str(draft_copy.parent))
    os.close(fd)
    tmp = Path(temp_name)
    try:
        SpreadsheetFile.export_xlsx(wb).save(str(tmp))
        os.replace(tmp, draft_copy)  # ⑥에 복사된 파일만 교체
    finally:
        tmp.unlink(missing_ok=True)
    _save_csv(audit_csv, records)
    return {'all_errors':len(records), 'missing_marked_deleted':updated,
            'actual_files_found':sum(r['_is_present'] for r in records),
            'unresolved':sum(r['보완결과서_반영상태']=='대기' for r in records),
            'sheets':seen_sheets}
