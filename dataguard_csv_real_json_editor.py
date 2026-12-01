# -*- coding: utf-8 -*-
"""DataGuard ⑤ CSV 기반 실제 JSON 수정기.

CSV 필수 열: 파일명, 프로퍼티, 기존값(JSON), 수정값(JSON)
실제 파일 열은 파일명이 #NAME? 등인 경우의 보조 근거로 사용합니다.
기본값은 검토(dry-run); --apply 사용 시 수정본만 별도 폴더에 생성합니다.
원본 데이터는 절대 덮어쓰지 않습니다.

Example (Windows PowerShell):
 python dataguard_csv_real_json_editor.py --plan "C:\\plan.csv" --data-dir "C:\\LabelingData" --project-id 017 --apply
"""
from __future__ import annotations

import argparse
import copy
import csv
import datetime as dt
import json
import re
import sys
import uuid
from collections import Counter, defaultdict
from pathlib import Path, PureWindowsPath

REQUIRED = ('파일명', '프로퍼티', '기존값(JSON)', '수정값(JSON)')
LOG_COLUMNS = ['Excel 행','파일명','실제 파일','프로퍼티','기존값(JSON)','수정값(JSON)', '처리 결과','수정본 경로','상세 사유']
PATH_PART = re.compile(r'([A-Za-z_][A-Za-z_0-9-]*)|\[(\d+)\]')


def load_plan(path: Path):
    with path.open('r', encoding='utf-8-sig', newline='') as f:
        reader = csv.DictReader(f)
        if not reader.fieldnames or any(c not in reader.fieldnames for c in REQUIRED):
            raise ValueError('CSV에 필수 열이 없습니다: ' + ', '.join(REQUIRED))
        return list(reader)


def field_tokens(path: str):
    path = path.strip()
    if not path:
        raise ValueError('프로퍼티 경로가 비었습니다')
    tokens = []; pos = 0
    for m in PATH_PART.finditer(path):
        sep = path[pos:m.start()]
        if (not tokens and sep) or (tokens and sep not in ('', '.')):
            raise ValueError('지원하지 않는 프로퍼티 경로: '+path)
        tokens.append(int(m.group(2)) if m.group(2) is not None else m.group(1))
        pos=m.end()
    if not tokens or pos != len(path):
        raise ValueError('지원하지 않는 프로퍼티 경로: '+path)
    return tokens


def get_parent(document, path):
    tokens=field_tokens(path)
    current=document
    for token in tokens[:-1]:
        current=current[token]
    last=tokens[-1]
    # Avoid inventing a new key; only change existing values.
    current[last]
    return current,last


def path_hint_filename(value):
    return PureWindowsPath(str(value or '').replace('/', '\\')).name


def resolve_file(rec, file_index, root):
    raw=str(rec.get('파일명','')).strip()
    real=str(rec.get('실제 파일','')).strip()
    filename = path_hint_filename(raw)
    if not filename.lower().endswith('.json') or filename in ('#NAME?', '#REF!'):
        filename=path_hint_filename(real)
    if not filename.lower().endswith('.json'):
        return None, '파일명 또는 실제 파일 열에서 JSON 파일명 확인 불가'
    options=file_index.get(filename.casefold(),[])
    if not options:
        return None, '라벨링 폴더에서 파일 미발견: '+filename
    if len(options)==1:
        return options[0],''
    # Duplicate basenames: consider relative path suffix only when it matches uniquely.
    hint=real.replace('\\','/').casefold()
    ranked=[p for p in options if hint and hint.endswith(p.relative_to(root).as_posix().casefold())]
    if len(ranked)==1:
        return ranked[0],''
    return None,'동일 파일명 여러 개 · 대상 불명확: '+filename


def write_csv(path, rows):
    path.parent.mkdir(parents=True,exist_ok=True)
    with path.open('w',encoding='utf-8-sig',newline='') as f:
        writer=csv.DictWriter(f,fieldnames=LOG_COLUMNS, extrasaction='ignore')
        writer.writeheader(); writer.writerows(rows)


def run(plan, data_dir, desktop, project_id, apply=False):
    plan=Path(plan).resolve(); data_dir=Path(data_dir).resolve(); desktop=Path(desktop).resolve()
    if not plan.is_file():raise ValueError('수정계획 CSV 파일이 없습니다: '+str(plan))
    if not data_dir.is_dir():raise ValueError('라벨링 데이터 폴더가 없습니다: '+str(data_dir))
    if not re.fullmatch(r'\d{3,4}',project_id):raise ValueError('사업번호는 017 같은 3~4자리 숫자여야 합니다')
    out_root=desktop/f'{project_id}보완_1차'/'보완_1차'
    dest_root=out_root/'2.라벨링데이터_1차'
    if out_root==data_dir or out_root.is_relative_to(data_dir) or data_dir.is_relative_to(out_root):
        raise ValueError('수정본이 원본 데이터 폴더와 겹치면 안 됩니다')
    records=load_plan(plan)
    file_index=defaultdict(list)
    for p in data_dir.rglob('*.json'):
        if p.is_file() and not p.is_symlink() and not p.is_relative_to(out_root):
            file_index[p.name.casefold()].append(p)
    groups=defaultdict(list); log=[]
    for rec in records:
        item={'Excel 행':rec.get('Excel 행',''),'파일명':rec.get('파일명',''),
              '실제 파일':rec.get('실제 파일',''),'프로퍼티':rec.get('프로퍼티',''),
              '기존값(JSON)':rec.get('기존값(JSON)',''),'수정값(JSON)':rec.get('수정값(JSON)',''),
              '처리 결과':'','수정본 경로':'','상세 사유':''}
        try:
            src,why=resolve_file(rec,file_index,data_dir)
            if why:raise ValueError(why)
            old=json.loads(rec['기존값(JSON)'])
            new=json.loads(rec['수정값(JSON)'])
            if old==new:raise ValueError('기존값과 수정값이 동일')
            tokens=field_tokens(rec['프로퍼티'])
            groups[src].append((rec,item,old,new,tokens))
        except (ValueError,KeyError,TypeError,json.JSONDecodeError) as e:
            item['처리 결과']='확인 필요';item['상세 사유']=str(e)
            log.append(item)
    # A failure in one row of a file blocks that entire file: never save a partial correction.
    corrected_files=0; corrected_fields=0
    for src, entries in sorted(groups.items(),key=lambda x: str(x[0])):
        try:
            with src.open('r',encoding='utf-8-sig') as f: original=json.load(f)
            edited=copy.deepcopy(original)
            seen={}
            for rec,item,old,new,tokens in entries:
                keypath=tuple(tokens)
                if keypath in seen and seen[keypath]!=(old,new):
                    raise ValueError('동일 프로퍼티에 상충하는 수정계획')
                seen[keypath]=(old,new)
                parent,key=get_parent(edited,rec['프로퍼티'])
                current=parent[key]
                if current != old:
                    raise ValueError(f'{rec["프로퍼티"]}: 기존값 불일치 (실제 {current!r}, 예상 {old!r})')
                parent[key]=new
            rel=src.relative_to(data_dir)
        except (OSError,ValueError,KeyError,IndexError,TypeError,json.JSONDecodeError) as e:
            for _,item,_,_,_ in entries:
                item['처리 결과']='수정 보류';item['상세 사유']=str(e)[:400];log.append(item)
            continue
        # Resolve the proper output path without altering source hierarchy.
        dest=dest_root/rel.parent/((rel.stem if rel.stem.endswith('_1차') else rel.stem+'_1차')+rel.suffix)
        if dest.exists():
            for _,item,_,_,_ in entries:
                item['처리 결과']='수정 보류';item['상세 사유']='동일 이름 수정본이 이미 존재해 덮어쓰기 금지';log.append(item)
            continue
        try:
            # Validate the staged object before writing.
            for rec,item,old,new,tokens in entries:
                parent,key=get_parent(edited,rec['프로퍼티'])
                if parent[key]!=new:raise ValueError('수정 후 값 재검증 실패')
            if apply:
                dest.parent.mkdir(parents=True,exist_ok=True)
                temporary=dest.with_name(dest.name+'.tmp_'+uuid.uuid4().hex[:8])
                try:
                    with temporary.open('w',encoding='utf-8') as f:
                        json.dump(edited,f,ensure_ascii=False,indent=2)
                        f.write('\n')
                    with temporary.open('r',encoding='utf-8') as f: check=json.load(f)
                    for rec,_,_,new,_ in entries:
                        parent,key=get_parent(check,rec['프로퍼티'])
                        if parent[key]!=new:raise ValueError('디스크 재검증 실패')
                    temporary.replace(dest)
                finally:
                    if temporary.exists():temporary.unlink()
                corrected_files+=1;corrected_fields+=len(seen)
            for rec,item,_,_,_ in entries:
                item['처리 결과']='수정·재검증 완료' if apply else '수정 가능 · 미적용(미리보기)'
                item['수정본 경로']=str(dest)
                item['상세 사유']='파일 원본 보존, 명시된 필드만 수정' if apply else '실행하려면 --apply 지정'
                log.append(item)
        except (OSError,ValueError,KeyError,IndexError,TypeError,json.JSONDecodeError) as e:
            for _,item,_,_,_ in entries:
                item['처리 결과']='수정 보류';item['상세 사유']=str(e)[:400];log.append(item)
    report_dir=out_root/'3.Other_1차' if apply else plan.parent
    timestamp=dt.datetime.now().strftime('%Y%m%d_%H%M%S')
    log_path=report_dir/f'CSV수정검증로그_{"적용" if apply else "미리보기"}_{timestamp}.csv'
    write_csv(log_path,log)
    stats=Counter(item['처리 결과'] for item in log)
    print('=== DataGuard 실제 데이터 수정 결과 ===')
    print('사업번호:',project_id,'CSV 오류행:',len(records))
    for key,count in stats.items():print(f'{key}: {count:,}건')
    print('수정된 JSON 파일:',corrected_files,'개 / 수정한 필드:',corrected_fields,'건')
    print('수정본 저장 폴더:',dest_root)
    print('상세 로그:',log_path)
    print('원본 JSON은 수정하지 않았습니다.')
    if not apply:print('현재 미리보기만 진행했습니다. 실제 적용하려면 --apply를 추가하세요.')
    return stats,log_path


def main():
    parser=argparse.ArgumentParser(description='보완결과서 CSV에 기재된 기존값→수정값을 JSON 파일에 정확히 적용')
    parser.add_argument('--plan',required=True,help='보완결과서_기반_수정계획.csv')
    parser.add_argument('--data-dir',required=True,help='원본 라벨링 데이터 폴더')
    parser.add_argument('--project-id',required=True,help='사업번호 (예: 017)')
    parser.add_argument('--desktop',default=str(Path.home()/'Desktop'),help='수정본 상위 폴더 (기본값: 사용자 Desktop)')
    parser.add_argument('--apply',action='store_true',help='실제 수정본 파일 생성(생략 시 미리보기만)')
    args=parser.parse_args()
    try:run(args.plan,args.data_dir,args.desktop,args.project_id,args.apply)
    except Exception as e:
        print(f'실행 중단: {type(e).__name__}: {e}',file=sys.stderr)
        return 1
    return 0


if __name__=='__main__':raise SystemExit(main())
