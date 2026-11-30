# -*- coding: utf-8 -*-
"""DataGuard ⑥: 전달용 보완결과서 사본의 미발견 상태 기록.

외부 의존성 없음. XLSX(OOXML)의 특정 셀 XML만 수정하며 원본 Excel/라벨은 건드리지 않음.
파일이 없다는 사실 != 실제 삭제 승인/완료.
"""
from __future__ import annotations

from collections import defaultdict, deque
import csv
import os
from pathlib import Path
import posixpath
import re
import tempfile
import zipfile
import xml.etree.ElementTree as ET
from xml.sax.saxutils import escape

from chatgpt_material_collector import (
    excel_sheets, identify_columns, basename_from_inspection, find_match, SUPPORTED)

X = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
FIELDS = ['검사오류시트', '검사행', '보완결과시트', '파일명', '오류유형', '검사프로퍼티',
          '선택한_최종폴더_매칭상태', '보완결과서_반영상태', '보완결과서_행']


def list_all_errors(inspection, file_index):
    records = []
    for source_sheet, sheet_rows in excel_sheets(Path(inspection)):
        if '오류 목록' not in source_sheet:
            continue
        header = None
        for line, cells in sheet_rows:
            if header is None:
                detected = identify_columns(cells)
                if 'filename' in detected and any(k in detected for k in ('kind','property','message')):
                    header = detected
                continue
            filename = basename_from_inspection(cells.get(header['filename'], ''))
            if Path(filename).suffix.lower() not in SUPPORTED:
                continue
            found, status = find_match(filename, file_index)
            records.append({
                '검사오류시트':source_sheet, '검사행':line,
                '보완결과시트':source_sheet.replace('오류 목록', '보완 목록'),
                '파일명':filename,
                '오류유형':cells.get(header.get('kind'), ''),
                '검사프로퍼티':cells.get(header.get('property'), ''),
                '선택한_최종폴더_매칭상태':status,
                '보완결과서_반영상태':'대기', '보완결과서_행':'',
                '_missing':found is None and '미발견' in status,
                '_present':found is not None,
            })
    return records


def _sheet_xml_paths(z):
    wb = ET.fromstring(z.read('xl/workbook.xml'))
    rel = ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
    relations = {elem.attrib['Id']:elem.attrib['Target'] for elem in rel}
    result = {}
    for sh in wb.findall(f'.//{{{X}}}sheet'):
        target = relations[sh.attrib[f'{{{R}}}id']]
        target = target.lstrip('/') if target.startswith('/') else posixpath.normpath(posixpath.join('xl', target))
        result[sh.attrib['name']] = target
    return result


def _replace_cell_text_in_row(body, address, value):
    """원래 셀의 s= 스타일 등 속성은 보존; 해당 셀 값만 inlineStr로 변경."""
    # 정규식이 다른 셀의 E6 등 문자열을 참조하더라도 잘못 선택하지 않도록 c의 r 속성만 확인
    cell = re.compile(r'(<c\b(?=[^>]*\br="'+re.escape(address)+r'")[^>]*)(?:/>|>(.*?)</c>)', re.S)
    found = cell.search(body)
    text = escape(value)
    inner = '<is><t xml:space="preserve">'+text+'</t></is>'
    if found:
        if found.group(2) and re.search(r'<(?:[A-Za-z_]+:)?f\b', found.group(2)):
            raise ValueError(f'{address}에 수식이 있어 자동 덮어쓰지 않습니다.')
        head = found.group(1)
        head = re.sub(r'\s+t="[^"]*"', '', head).rstrip()
        new = head+' t="inlineStr">'+inner+'</c>'
        return body[:found.start()]+new+body[found.end():]
    new = f'<c r="{address}" t="inlineStr">{inner}</c>'
    # 누락된 셀은 행 끝에 추가 (수정 대상 시트에만 영향)
    return body+new


def _patch_xml(data, changes):
    text = data.decode('utf-8')
    for line, colvalues in sorted(changes.items()):
        pattern = re.compile(r'(<row\b(?=[^>]*\br="'+str(line)+r'")[^>]*>)(.*?)(</row>)', re.S)
        hit = pattern.search(text)
        if hit is None:
            raise ValueError(f'{line}행 워크시트 XML을 찾을 수 없습니다.')
        row_body = hit.group(2)
        for col, value in colvalues.items():
            row_body = _replace_cell_text_in_row(row_body, f'{col}{line}', str(value))
        text = text[:hit.start()]+hit.group(1)+row_body+hit.group(3)+text[hit.end():]
    ET.fromstring(text.encode('utf-8'))
    return text.encode('utf-8')


def _write_modified_zip(draft_copy, sheet_changes):
    with zipfile.ZipFile(draft_copy, 'r') as zin:
        mapping = _sheet_xml_paths(zin)
        replacements = {}
        for name, row_changes in sheet_changes.items():
            if name not in mapping:
                raise ValueError(f'보완결과서에서 시트를 찾지 못함: {name}')
            sheetpath = mapping[name]
            replacements[sheetpath] = _patch_xml(zin.read(sheetpath), row_changes)
        fd, tmp_name = tempfile.mkstemp(prefix='dataguard_materials_', suffix='.xlsx', dir=str(draft_copy.parent))
        os.close(fd)
        tmp = Path(tmp_name)
        try:
            with zipfile.ZipFile(tmp, 'w') as zout:
                for entry in zin.infolist():
                    zout.writestr(entry, replacements.get(entry.filename, zin.read(entry.filename)))
            with zipfile.ZipFile(tmp, 'r') as test:
                broken = test.testzip()
                if broken:
                    raise ValueError(f'XLSX ZIP 무결성 실패: {broken}')
            os.replace(tmp, draft_copy)
        finally:
            tmp.unlink(missing_ok=True)


def reconcile_copied_draft(inspection, draft_copy, file_index, audit_csv,
                           missing_means_deleted=True):
    """지정 최종 폴더 미발견 -> 전달용 사본 E/F에 사용자 처리 문구만 기록.

    삭제 완료를 독립 검증하지 않으며 기존 완료 집계/파일명/구문규칙은 보존.
    """
    records = list_all_errors(inspection, file_index)
    draft_copy = Path(draft_copy)
    groups = defaultdict(lambda: defaultdict(deque))
    for rec in records:
        groups[rec['보완결과시트']][rec['파일명'].casefold()].append(rec)
    sheet_changes = {}
    updated = 0
    actual_sheets = set()
    for sheet_name, rows in excel_sheets(draft_copy):
        if sheet_name not in groups:
            continue
        actual_sheets.add(sheet_name)
        files = groups[sheet_name]
        cols = None
        modifications = {}
        for line, cells in rows:
            if cols is None:
                header = identify_columns(cells)
                heads = {re.sub(r'\s+','',str(value)):index for index,value in cells.items()}
                if 'filename' in header and '보완후' in heads:
                    if header['filename'] != 1 or heads['보완후'] != 5:
                        raise ValueError(f'{sheet_name}: A열 파일명 / E열 보완 후 양식이 아닙니다.')
                    cols = header
                continue
            name = basename_from_inspection(cells.get(cols['filename'],''))
            queue = files.get(name.casefold())
            if not queue:
                continue
            rec = queue.popleft()
            rec['보완결과서_행'] = line
            if rec['_missing'] and missing_means_deleted:
                modifications[line] = {
                    'E':'오류가 있는 데이터 삭제',
                    'F':'지정 최종 보완 폴더에서 오류 파일 미발견에 따른 처리 기록. 실제 삭제·제외 이력 및 승인 여부 별도 확인 필요 (완료 확정 아님).'
                }
                rec['보완결과서_반영상태'] = '최종 폴더 미발견 · E열 삭제 처리 문구 기록(확인 필요)'
                updated += 1
            elif rec['_present']:
                rec['보완결과서_반영상태'] = '실제 파일 발견 · 내용 재검증 필요 (초안 유지)'
            else:
                rec['보완결과서_반영상태'] = '파일명 매칭 모호 · 초안 유지'
        if cols is None:
            raise ValueError(f'{sheet_name}: 파일명/보완 후 헤더를 찾을 수 없습니다.')
        for name, queue in files.items():
            if queue:
                raise ValueError(f'{sheet_name}: 검사 오류행과 보완결과서 행 매칭 불일치: {name} {len(queue)}건')
        if modifications:
            sheet_changes[sheet_name] = modifications
    if set(groups) - actual_sheets:
        raise ValueError('누락된 보완결과서 시트: '+', '.join(sorted(set(groups)-actual_sheets)))
    if sheet_changes:
        _write_modified_zip(draft_copy, sheet_changes)
    with Path(audit_csv).open('w',newline='',encoding='utf-8-sig') as fp:
        writer = csv.DictWriter(fp, fieldnames=FIELDS)
        writer.writeheader()
        writer.writerows({key:rec.get(key,'') for key in FIELDS} for rec in records)
    return {
        'all_errors':len(records), 'missing_marked_deleted':updated,
        'actual_files_found':sum(r['_present'] for r in records),
        'unresolved':sum(r['보완결과서_반영상태']=='대기' for r in records),
        'sheets':len(actual_sheets),
    }
