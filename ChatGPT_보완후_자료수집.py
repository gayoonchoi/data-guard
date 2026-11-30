#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""DataGuard / ChatGPT 공유용 대표 오류 샘플 수집기.

기능: TTA 검사결과서 오류 목록을 읽고 실제 라벨링 폴더에서 관련 파일을 소량 복사.
       보완결과서·검사결과서도 복사, 오류별 출처 CSV와 ChatGPT 요청문 생성.
       원본 검사·보완결과서와 라벨링데이터는 절대로 수정하지 않음.

실행 예:
  python ChatGPT_보완후_자료수집.py
  python ChatGPT_보완후_자료수집.py --inspection "검사.xlsx" --draft "보완.xlsx" --data-dir "라벨링폴더"
  python ChatGPT_보완후_자료수집.py --zip-only --output-dir "ChatGPT 보완 후 상태"
"""
from __future__ import annotations

import argparse
import collections
import csv
import hashlib
import json
import os
from pathlib import Path
import posixpath
import re
import shutil
import sys
import zipfile
import xml.etree.ElementTree as ET
from datetime import datetime

NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
SUPPORTED = {'.json', '.jsonl', '.txt', '.csv', '.tsv', '.xml'}
SKIP_FOLDERS = {'.git', '__pycache__', 'node_modules', 'ChatGPT 보완 후 상태'}


def choose_file(title: str) -> Path:
    from tkinter import Tk, filedialog
    root = Tk(); root.withdraw(); root.attributes('-topmost', True)
    try:
        value = filedialog.askopenfilename(
            title=title, filetypes=[('Excel 통합문서', '*.xlsx'), ('모든 파일', '*.*')])
    finally:
        root.destroy()
    if not value:
        raise SystemExit('사용자가 파일 선택을 취소했습니다.')
    return Path(value)


def choose_dir(title: str) -> Path:
    from tkinter import Tk, filedialog
    root = Tk(); root.withdraw(); root.attributes('-topmost', True)
    try:
        value = filedialog.askdirectory(title=title, mustexist=True)
    finally:
        root.destroy()
    if not value:
        raise SystemExit('사용자가 폴더 선택을 취소했습니다.')
    return Path(value)


def excel_sheets(xlsx_path: Path):
    """OOXML 기반 스트리밍. 별도 Excel 라이브러리 설치 불필요."""
    with zipfile.ZipFile(xlsx_path) as z:
        workbook = ET.fromstring(z.read('xl/workbook.xml'))
        rel_xml = ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
        rels = {e.attrib['Id']: e.attrib['Target'] for e in rel_xml}
        strings = []
        if 'xl/sharedStrings.xml' in z.namelist():
            root = ET.fromstring(z.read('xl/sharedStrings.xml'))
            strings = [''.join(t.text or '' for t in si.iter(f'{{{NS}}}t'))
                       for si in root.findall(f'{{{NS}}}si')]
        for sheet in workbook.findall(f'.//{{{NS}}}sheet'):
            name = sheet.attrib.get('name', '')
            target = rels[sheet.attrib[f'{{{REL_NS}}}id']]
            target = (target.lstrip('/') if target.startswith('/')
                      else posixpath.normpath(posixpath.join('xl', target)))
            if target not in z.namelist():
                continue
            yield name, read_rows(z, target, strings)


def read_rows(z, sheet_name, shared):
    with z.open(sheet_name) as inp:
        for _ev, el in ET.iterparse(inp, events=('end',)):
            if el.tag != f'{{{NS}}}row':
                continue
            cells = {}
            for c in el.findall(f'{{{NS}}}c'):
                ref = c.attrib.get('r', '')
                m = re.match(r'([A-Z]+)', ref)
                if not m:
                    continue
                col = 0
                for char in m.group(1):
                    col = col * 26 + (ord(char) - 64)
                value = c.find(f'{{{NS}}}v')
                inline = c.find(f'{{{NS}}}is')
                val = value.text if value is not None else None
                if inline is not None:
                    val = ''.join(t.text or '' for t in inline.iter(f'{{{NS}}}t'))
                if c.attrib.get('t') == 's' and val is not None:
                    try:
                        val = shared[int(val)]
                    except (ValueError, IndexError):
                        pass
                if val is not None:
                    cells[col] = str(val).strip()
            yield int(el.attrib.get('r', 0)), cells
            el.clear()


def normalize_header(s):
    return re.sub(r'\s+', '', str(s or '')).replace('(', '').replace(')', '').lower()


def identify_columns(cells):
    columns = {}
    for idx, val in cells.items():
        name = normalize_header(val)
        if name in ('파일명', '파일명원본', '대상파일명', '오류파일명', '원본파일명'):
            columns['filename'] = idx
        elif name in ('파일경로', '파일위치'):
            columns['filepath'] = idx
        elif name in ('검사항목', '오류유형', '오류항목', '검사유형'):
            columns['kind'] = idx
        elif name in ('검사프로퍼티', '프로퍼티', '프로퍼티명', '오류위치', '필드경로'):
            columns['property'] = idx
        elif name in ('검사규칙', '구문규칙', '적용규칙'):
            columns['rule'] = idx
        elif name in ('오류메시지', '오류내용', '오류값', '오류상세'):
            columns['message'] = idx
    return columns


def basename_from_inspection(raw):
    s = str(raw or '').strip().strip('"').strip("'")
    s = re.sub(r'\s+\(\d+\)\s*$', '', s)  # 예: dialogue.json (36955)
    return Path(s.replace('\\', '/')).name


def collect_inspection_cases(workbook: Path, max_groups: int, candidates_per_group: int):
    groups = collections.OrderedDict()
    stats = collections.Counter()
    for sheetname, rows in excel_sheets(workbook):
        if '오류 목록' not in sheetname:
            continue
        columns = None
        for rownum, values in rows:
            if columns is None:
                candidate = identify_columns(values)
                if 'filename' in candidate and ('kind' in candidate or
                                                'property' in candidate or 'message' in candidate):
                    columns = candidate
                continue
            filename = basename_from_inspection(values.get(columns['filename'], ''))
            if not filename or Path(filename).suffix.lower() not in SUPPORTED:
                continue
            kind = values.get(columns.get('kind'), '').strip()
            prop = values.get(columns.get('property'), '').strip()
            rule = values.get(columns.get('rule'), '').strip()
            message = values.get(columns.get('message'), '').strip()
            # 종류/프로퍼티/규칙별로 그룹화. 실제 오류값은 그룹 기준에서 제외.
            key = (sheetname, kind, prop, rule)
            stats['오류행_전체'] += 1
            if key not in groups and len(groups) >= max_groups:
                stats['유형한도_제외행'] += 1
                continue
            group = groups.setdefault(key, [])
            if len(group) < candidates_per_group:
                group.append({'시트':sheetname, '행번호':rownum, '오류파일명':filename,
                              '오류유형':kind, '검사프로퍼티':prop, '검사규칙':rule,
                              '검사오류메시지':message})
    return groups, stats


def scan_label_folder(root: Path):
    index = collections.defaultdict(list)
    files = 0
    for current, dirs, names in os.walk(root, followlinks=False):
        dirs[:] = [d for d in dirs if d not in SKIP_FOLDERS and not d.startswith('.')]
        for name in names:
            path = Path(current) / name
            if path.suffix.lower() not in SUPPORTED or path.is_symlink():
                continue
            index[name.casefold()].append(path)
            files += 1
    return index, files


def find_match(original: str, index):
    original = Path(original).name
    exact = index.get(original.casefold(), [])
    if len(exact) == 1:
        return exact[0], '원본파일명 정확히 일치'
    if len(exact) > 1:
        return None, f'동일 파일명 중복 {len(exact)}건 (자동 선택 금지)'
    stem, suffix = Path(original).stem, Path(original).suffix
    # 보완 차수 접미사는 _1차, _2차 등으로 한정함
    matches = []
    for step in range(1, 11):
        matches.extend(index.get(f'{stem}_{step}차{suffix}'.casefold(), []))
    if len(matches) == 1:
        return matches[0], '보완 회차 접미사로 매칭'
    if len(matches) > 1:
        return None, f'회차/경로 후보 중복 {len(matches)}건 (자동 선택 금지)'
    return None, '선택한 폴더에서 해당 오류 파일 미발견 (삭제 확정 아님)'


def short_unique_name(path: Path, target_dir: Path):
    stem = path.stem
    ext = path.suffix
    filename = f'{stem}{ext}'
    if not (target_dir/filename).exists():
        return filename
    tag = hashlib.sha256(str(path).encode('utf-8')).hexdigest()[:8]
    return f'{stem}_{tag}{ext}'


def write_csv(path, records, fields):
    with path.open('w', encoding='utf-8-sig', newline='') as fp:
        w = csv.DictWriter(fp, fieldnames=fields, extrasaction='ignore')
        w.writeheader()
        for item in records:
            w.writerow(item)


def run_collect(args):
    inspection = Path(args.inspection) if args.inspection else choose_file('1. TTA 검사결과서 선택')
    draft = Path(args.draft) if args.draft else choose_file('2. 기존 보완결과서 선택')
    data_dir = Path(args.data_dir) if args.data_dir else choose_dir('3. 라벨링데이터 폴더 선택')
    for item in (inspection, draft, data_dir):
        if not item.exists():
            raise SystemExit(f'파일/폴더 없음: {item}')
    output_root = Path(args.output_dir) if args.output_dir else inspection.parent/'ChatGPT 보완 후 상태'
    # 반복 실행 시 이전 자료와 뒤섞이지 않도록 실행별 폴더를 분리
    m = re.search(r'\((\d{3})\)', inspection.name)
    project = m.group(1) if m else '프로젝트'
    run_id = datetime.now().strftime('%Y%m%d_%H%M%S_%f')
    output = output_root / f'{project}_{run_id}'
    # 폴더가 입력 데이터 폴더와 동일하다면 원본 수정 위험이 있으므로 차단
    if data_dir.resolve() == output_root.resolve():
        raise SystemExit('출력 폴더가 라벨링 데이터 폴더와 동일합니다. 다른 위치를 지정하세요.')
    out_i = output/'1_검사결과서'
    out_d = output/'2_보완결과서'
    out_l = output/'3_대표_라벨링데이터'
    out_m = output/'4_검증메타데이터'
    for folder in (out_i, out_d, out_l, out_m):
        folder.mkdir(parents=True, exist_ok=True)
    # 동일 이름이 존재하면 기존에 수집한 파일을 무조건 덮어쓰지 않고 중단
    for src, dest in ((inspection, out_i/inspection.name), (draft, out_d/draft.name)):
        if dest.exists() and src.resolve() != dest.resolve():
            if hashlib.sha256(src.read_bytes()).digest() != hashlib.sha256(dest.read_bytes()).digest():
                raise SystemExit(f'출력 폴더에 다른 내용의 동명 파일이 있습니다: {dest}\n'
                                 '이전 폴더 이름을 바꾸거나 --output-dir을 새로 지정하세요.')
        elif not dest.exists():
            shutil.copy2(src, dest)
    print('[1/3] 검사결과서 오류 유형 분석 중...')
    groups, stats = collect_inspection_cases(inspection, args.max_groups, args.candidates_per_group)
    print('[2/3] 실제 라벨링데이터 폴더에서 파일 검색 중...')
    index, scanned = scan_label_folder(data_dir)
    print('[3/3] 대표 오류 사례 복사 및 목록 작성 중...')
    selected = []
    all_manifest = []
    copied_files = set()
    group_copied = collections.Counter()
    group_details = []
    for number, (key, candidates) in enumerate(groups.items(), 1):
        group_id = f'TYPE-{number:03d}'
        found = 0
        for case in candidates:
            original = case['오류파일명']
            actual, status = find_match(original, index)
            rec = {**case, '대표유형ID':group_id, '매칭상태':status,
                   '실제파일상대경로':(actual.resolve().relative_to(data_dir.resolve()).as_posix() if actual else ''),
                   '패키지내파일명':'', '원본검증여부':'미검증',
                   '파일선택목적':'검사결과서에 기록된 오류 파일의 현재 사본'}
            if actual and len(copied_files) < args.max_files and group_copied[group_id] < args.per_group:
                # 일부 대용량 라벨링 파일을 실수로 옮기지 않도록 제한
                if actual.stat().st_size > args.max_file_mb * 1024 * 1024:
                    rec['매칭상태'] = f'파일 존재하나 크기 {actual.stat().st_size:,}B로 복사 제외'
                else:
                    if actual.resolve() not in copied_files:
                        new_name = short_unique_name(actual, out_l)
                        shutil.copy2(actual, out_l/new_name)
                        copied_files.add(actual.resolve())
                        group_copied[group_id] += 1
                        selected.append(str(out_l/new_name))
                        rec['패키지내파일명'] = f'3_대표_라벨링데이터/{new_name}'
                        rec['원본검증여부'] = '검사 당시 오류로 기록됨; 현재 오류 재현 여부는 미검증'
                    else:
                        rec['매칭상태'] += ' (이미 다른 유형에서 대표 파일로 선정)'
            elif actual:
                rec['매칭상태'] += ' (샘플 수 제한으로 복사 제외)'
            all_manifest.append(rec)
            if actual: found += 1
        group_details.append({'대표유형ID':group_id, '시트':key[0], '오류유형':key[1],
                              '검사프로퍼티':key[2], '검사규칙':key[3],
                              '검사결과서상후보수':len(candidates),
                              '현재폴더매칭후보수':found,
                              '대표파일복사수':group_copied[group_id]})
    fields = ['대표유형ID', '시트','행번호','오류파일명','오류유형','검사프로퍼티',
              '검사규칙','검사오류메시지','매칭상태','패키지내파일명',
              '원본검증여부','파일선택목적','실제파일상대경로']
    write_csv(out_m/'대표오류_파일매칭표.csv', all_manifest, fields)
    write_csv(out_m/'오류유형_요약.csv', group_details,
              ['대표유형ID','시트','오류유형','검사프로퍼티','검사규칙',
               '검사결과서상후보수','현재폴더매칭후보수','대표파일복사수'])
    stats_obj = {'수집일시': datetime.now().isoformat(timespec='seconds'),
                 '검사결과서':inspection.name, '보완결과서':draft.name,
                 '라벨링데이터폴더':data_dir.name, '검색한라벨링파일수':scanned,
                 '검사결과서오류행수':stats['오류행_전체'],
                 '대표오류유형수':len(groups),'대표라벨링파일복사수':len(selected),
                 '수집기제한':{'최대유형수':args.max_groups,'유형별최대복사':args.per_group,
                           '전체최대복사':args.max_files,'파일별최대MB':args.max_file_mb}}
    (out_m/'수집결과.json').write_text(json.dumps(stats_obj, indent=2, ensure_ascii=False), encoding='utf-8')
    prompt = f'''DataGuard Agent 보완 전·후 작성용 Python 코드를 만들어 주세요.

첨부자료:
- 1_검사결과서: TTA 검사결과서 원본
- 2_보완결과서: 기존 보완결과서 양식
- 3_대표_라벨링데이터: 실제 데이터 폴더에서 검사결과서 파일명과 매칭되어 복사된 일부 샘플
- 4_검증메타데이터: 오류 유형/파일명/프로퍼티/규칙/현재폴더의 파일 매칭 여부

다음 조건을 지켜 주세요.
1. 검사결과서의 오류 목록과 해당 사업 구문규칙을 읽어 실제 파일의 오류 여부를 재검증하세요.
2. 보완 전에는 확인된 실제값과 위반 규칙을, 보완 후에는 한국어 수정 제안 문장을 작성하세요.
3. 최종 폴더에서 오류 파일이 미발견되면 '파일 미발견' 사실과 '삭제 완료' 판단을 구별하세요.
4. 샘플은 일부이며 대표 오류 유형만 보여 줍니다. 전체 폴더를 검사하는 범용 코드를 작성하세요.
5. 데이터가 수정되거나 오류가 이미 해결된 경우 검사 당시 오류와 현재 상태를 구분하세요.
6. 실제 자료에 없는 정답/수정 완료를 임의로 만들어내지 마세요.
7. 검사결과서/보완결과서/실제 원본 라벨링데이터는 수정하지 마세요.
8. 기존 보완결과서의 시트/규칙/서식/행 순서는 유지하고 새 Excel에 D/E/F 등 보완 전후 관련 열을 기록하세요.
9. argparse 인자는 --inspection, --data-dir, --draft, --output을 사용하고 실행 가능한 하나의 .py 파일을 제공하세요.

참고: 선택된 데이터 폴더에서 검사결과서 오류 행 {stats['오류행_전체']}건 중 대표 유형 {len(groups)}개를 분석했고, 대표 라벨링 샘플 {len(selected)}개를 복사했습니다.
라벨링 샘플이 0개인 경우 검사 당시의 오류 파일이 최종 폴더에 남아있지 않을 수 있으므로, 누락 목록을 검토하고 필요한 경우 검사 시점 데이터의 허용된 샘플을 추가로 제공하겠습니다.
'''
    (output/'ChatGPT_요청_프롬프트.txt').write_text(prompt, encoding='utf-8')
    checklist = '''[외부 전달 전 필수 확인]
이 폴더에는 회사/TTA 업무자료 및 개인 정보가 포함될 수 있습니다.
- TTA/회사의 외부 ChatGPT 업로드·공유 허용 여부를 먼저 확인하세요.
- 검사결과서·보완결과서의 기밀정보와 샘플의 인적/음성 전사 정보가 포함되는지 검토하세요.
- 전송이 허용되지 않는다면 공유하지 말고 승인된 비식별·가공 자료로 대체하세요.
- 샘플은 오류 당시 원본이 아니라 선택한 '현재' 폴더에 존재한 파일입니다.
- 현재 파일의 오류 재현 여부는 이 수집기로 검증하지 않았습니다.
- 파일 부재는 삭제 완료의 증거가 아닙니다. 폴더/파일명 매칭을 점검하세요.
- 먼저 4_검증메타데이터/대표오류_파일매칭표.csv 에서 미발견/중복 상태를 확인하세요.
- ZIP 생성은 별도의 명령으로만 가능합니다. 자동 업로드는 하지 않습니다.
'''
    (output/'업로드_전_보안확인.txt').write_text(checklist, encoding='utf-8')
    print('\n[완료] ChatGPT 전달 자료 폴더:', output)
    print(' 오류행:', stats['오류행_전체'], '| 대표 유형:', len(groups),
          '| 실제 샘플 복사:', len(selected), '| 라벨링 전체 파일 탐색:', scanned)
    if not selected:
        print('[주의] 대표 오류 파일이 현재 폴더에서 발견되지 않았습니다. 삭제 확정은 아닙니다.')
        print('       필요한 경우 검사 시점의 원본 데이터 폴더로 다시 수집하세요.')
    print('[중요] 회사의 외부 공유 허용 여부 확인 전에는 파일을 ChatGPT에 업로드하지 마세요.')
    return output


def make_zip(output: Path):
    if not output.is_dir():
        raise SystemExit(f'보낼 자료 폴더를 찾지 못했습니다: {output}')
    checklist = output/'업로드_전_보안확인.txt'
    if not checklist.exists():
        raise SystemExit('자료 수집 폴더가 아닙니다. 먼저 자료 수집 단계를 실행하세요.')
    print(checklist.read_text(encoding='utf-8'))
    print('ZIP 대상 폴더:', output)
    response = input('외부 반출 허용 및 파일 내용 검토를 마쳤으면 정확히 SHARE 입력: ').strip()
    if response != 'SHARE':
        print('ZIP 생성 취소. 파일은 외부로 전송되지 않았습니다.')
        return
    path = output.parent/(output.name + '_전달용.zip')
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED, compresslevel=6) as z:
        for file in output.rglob('*'):
            if file.is_file() and not file.is_symlink():
                # 파일 매칭 CSV의 실제 로컬 경로도 업무자료일 수 있으므로 파일에서 따로 검토
                z.write(file, file.relative_to(output))
    with zipfile.ZipFile(path) as z:
        assert z.testzip() is None
    print('[생성 완료]', path)
    print('자동 업로드하지 않았습니다. 승인 후 직접 첨부하세요.')


def main():
    p = argparse.ArgumentParser(description='ChatGPT 보완 후 상태 자료 수집기 (원본 보존)')
    p.add_argument('--inspection', help='검사결과서 .xlsx')
    p.add_argument('--draft', help='보완결과서 초안 .xlsx')
    p.add_argument('--data-dir', help='실제 라벨링데이터 폴더')
    p.add_argument('--output-dir', help='출력 폴더 (미설정시 검사결과서 옆에 생성)')
    p.add_argument('--max-files', type=int, default=9, help='라벨링 샘플 최대 파일 수')
    p.add_argument('--per-group', type=int, default=3, help='유형별 최대 샘플')
    p.add_argument('--max-groups', type=int, default=12, help='최대 오류 유형 수')
    p.add_argument('--candidates-per-group', type=int, default=40,
                   help='대표 유형별 검색 후보 파일 수')
    p.add_argument('--max-file-mb', type=float, default=5.0,
                   help='각 라벨링 파일의 최대 복사 크기(MB)')
    p.add_argument('--zip-only', action='store_true', help='기존 수집 폴더를 ZIP으로 묶기 (명시적 동의 필요)')
    args = p.parse_args()
    if args.zip_only:
        make_zip(Path(args.output_dir) if args.output_dir else choose_dir('ZIP으로 만들 ChatGPT 보완 후 상태 폴더 선택'))
    else:
        run_collect(args)


if __name__ == '__main__':
    main()
