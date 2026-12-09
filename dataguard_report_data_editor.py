# -*- coding: utf-8 -*-
"""DataGuard: ④ 보완결과서에 명시된 값 변경을 별도 1차 JSON 수정본으로 적용.

보안: 원본 데이터/보고서 변경 금지, 명시적 승인, 수정 전 일치 검사, 수정 후 재검증.
지원: JSON 파일의 단일 프로퍼티 경로 (e.g. annotations[0].category_name).
지원하지 않는 복잡한/불명확한 변경은 수동 검토 로그에 남긴다.
"""
from __future__ import annotations
import csv
import hashlib
import json
import os
import re
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path
from uuid import uuid4
import openpyxl
from dataguard_absence_policy import CHECK, ABSENCE, safe_reference, combined_reference, absence_evidence, can_verify_absence
from dataguard_output_policy import Status, final_text, pending_row, note_text, put_literal, final_summary_label, existing_detail, original_value
from dataguard_value_rules import read_string_rules, string_spec, valid_string

COLUMNS = ['시트','Excel 행','파일명','오류 유형','프로퍼티','보완 전','보완 후','기존값(JSON)','수정값(JSON)','현재 상태','수정 승인','실제 파일','처리 유형','제외 정책','파일경로']
LOG_COLUMNS=['시트','Excel 행','파일명','프로퍼티','처리 상태','보완 전 실제값','보완 후 실제값','저장 파일','설명','파일경로']
PATH_PATTERN=re.compile(r'[A-Za-z_][\w-]*(?:\[\d+\]|\.[A-Za-z_][\w-]*|\[\d+\])*')
TOKENS=re.compile(r'([A-Za-z_][\w-]*)|\[(\d+)\]')
REPLACEMENT=re.compile(r'["“](.*?)["”]\s*(?:→|->|⇒)\s*["“](.*?)["”]')
OTHER=re.compile(r'유효값\s*["“](.*?)["”]\s*사용\s*/\s*현재\s*확인값\s*["“](.*?)["”]')


def _jsonval(value):
    return json.dumps(value,ensure_ascii=False)


def _parse_changes(before, after):
    after=str(after or '')
    matches=REPLACEMENT.findall(after)
    if len(matches)==1:
        return matches[0]
    if len(matches)>1:
        return None
    matches=OTHER.findall(after)
    if len(matches)==1:
        new, old=matches[0]
        return old,new
    return None


def _tokens(path):
    path=str(path or '').strip()
    if not PATH_PATTERN.fullmatch(path):
        raise ValueError('지원하지 않는 경로 표현: '+path)
    ts=[]; pos=0
    for m in TOKENS.finditer(path):
        if m.start()!=pos and path[pos:m.start()]!='.':
            raise ValueError('잘못된 프로퍼티 경로')
        ts.append(int(m.group(2)) if m.group(2) is not None else m.group(1))
        pos=m.end()
    if pos!=len(path):raise ValueError('지원하지 않는 경로')
    return ts


def _locate(data, path):
    ts=_tokens(path); obj=data
    for key in ts[:-1]:
        obj=obj[key]
    return obj,ts[-1]


def _read_json(path):
    return json.loads(path.read_text(encoding='utf-8-sig'))


def _get(obj,key):
    return obj[key]


def _write_csv(path, rows, cols):
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open('w',encoding='utf-8-sig',newline='') as f:
        w=csv.DictWriter(f,fieldnames=cols,extrasaction='ignore');w.writeheader();w.writerows(rows)


def _read_csv(path):
    with Path(path).open('r',encoding='utf-8-sig',newline='') as f:
        return list(csv.DictReader(f))


EXCLUDED = '파일 제외·재검증 완료'
EXISTING = '기존 보완값·재검증 완료'

def _array_rules(report):
    """Read only unambiguous array / item rules in inspection-rule sheets."""
    out={}
    wb=openpyxl.load_workbook(report,read_only=True,data_only=True)
    try:
        for ws in wb:
            m=re.fullmatch(r'(\d+)\. 검사 구문규칙',ws.title)
            if not m: continue
            stack=[]; entries={}
            for r in ws.iter_rows(min_row=3,values_only=True):
                if len(r)<12: continue
                names=[(i,str(x).strip()) for i,x in enumerate(r[:4]) if x is not None]
                if len(names)!=1: continue
                i,name=names[0]
                if i>len(stack): continue
                stack=stack[:i]+[name]
                entries[tuple(stack)]=tuple(r[4:12])
            for path,rule in entries.items():
                if rule[0]!='array' or rule[3] is None: continue
                children={k[len(path):]:v for k,v in entries.items() if len(k)>len(path) and k[:len(path)]==path}
                out[(m[1],'.'.join(path))]=(rule,children)
    finally: wb.close()
    return out

def _array_value_ok(value,spec):
    """Validate only supported explicit constraints; unknown rules fail closed."""
    import math
    def valid(v,rule):
        typ,required,allowed,lo,hi,pattern,other,nullable=rule
        if v is None: return nullable=='Y'
        types={'array':list,'object':dict,'string':str,'number':(int,float),'integer':int,'boolean':bool}
        if typ not in types or not isinstance(v,types[typ]) or (typ in ('number','integer') and isinstance(v,bool)): return False
        if typ in ('number','integer') and not math.isfinite(v): return False
        if other not in (None,'',False,'false'): return False
        if other in (False,'false') and typ!='object': return False
        if allowed not in (None,''): return False
        if pattern and (not isinstance(v,str) or re.fullmatch(str(pattern),v) is None): return False
        measure=len(v) if typ in ('array','string') else v
        if lo is not None and (not isinstance(measure,(int,float)) or measure<float(lo)): return False
        if hi is not None and (not isinstance(measure,(int,float)) or measure>float(hi)): return False
        return True
    try:
        rule,children=spec
        if not valid(value,rule): return False
        if not children: return False # element schema unknown
        item=children.get(('{}',))
        if not item or any(k!=('{}',) and (len(k)!=2 or k[0]!='{}') for k in children): return False
        fields={k[1]:v for k,v in children.items() if len(k)==2}
        for obj in value:
            if not valid(obj,item) or not isinstance(obj,dict): return False
            if item[6] in (False,'false') and set(obj)-set(fields): return False
            for name,r in fields.items():
                if name not in obj:
                    if r[1]=='Y': return False
                elif not valid(obj[name],r): return False
        return True
    except (TypeError,ValueError,OverflowError,re.error): return False

def _array_spec(rules,rec):
    m=re.match(r'(\d+)\.',rec.get('시트',''))
    return rules.get((m[1],rec.get('프로퍼티'))) if m else None

def _array_error(rec):
    return rec.get('오류 유형')=='value 유효범위 오류' and str(rec.get('보완 전','')).strip()=='검사 당시 오류: []'


def _existing_value_ok(current, parent, key, rec, array_rules, scalar_rules, old):
    if old == []:
        return _array_value_ok(current,_array_spec(array_rules,rec))
    spec=string_spec(scalar_rules,rec['시트'],rec['프로퍼티'])
    return bool(spec and isinstance(old,str) and old not in spec[0] and valid_string(current,spec,parent,key))


def _base_name(name):
    f=Path(str(name).replace('\\','/')).name
    q=Path(f)
    return (re.sub(r'_\d+차$', '', q.stem)+q.suffix).casefold()

def _file_reference(rec):
    return combined_reference(rec.get('파일명'),rec.get('파일경로'))


class _FileIndex(defaultdict):
    def __init__(self, root):
        super().__init__(list)
        self.root=root
        self.parents=set()
        self.scope_cache={}


def _index_files(directory, exclude=None):
    directory=Path(directory).resolve()
    if not directory.is_dir():raise ValueError('실제 라벨링 데이터 폴더가 없습니다.')
    files=_FileIndex(directory)
    exclude=Path(exclude).resolve() if exclude else None
    from dataguard_full_dataset import scan_files
    for p in scan_files(directory).values():
        if exclude and (p == exclude or exclude in p.parents):
            continue
        if p.suffix.lower()=='.json':
            files[_base_name(p.name)].append(p)
            files.parents.add(p.parent)
    return files


def _resolve(files,name):
    ref=safe_reference(name)
    if ref is None:return None,'파일 식별자 확인 필요'
    if ref.suffix.lower()!='.json':return None,'지원하지 않는 개별 파일 유형 · 수동 확인 필요'
    candidates=files.get(_base_name(ref.name),[])
    if not candidates:return None,'실제 파일 미발견'
    if len(candidates)!=1:return None,'동일 파일명 중복 · 수동 확인 필요'
    candidate=candidates[0]
    parts=ref.parts[:-1]
    if parts and tuple(x.casefold() for x in candidate.parent.parts[-len(parts):])!=tuple(x.casefold() for x in parts):
        return None,'상대경로 불일치 · 수동 확인 필요'
    # An explicit round cannot silently match a different revision.
    rev=re.search(r'_([0-9]+차)$',ref.stem)
    if rev and not candidate.stem.endswith('_'+rev[1]):
        return None,'회차 불일치 · 수동 확인 필요'
    return candidate,''


def confirmed_absent(files, rec):
    """Direct-file adapter. No LLM prose or fixed folder name is evidence."""
    ref=safe_reference(_file_reference(rec))
    if ref is None or ref.suffix.lower()!='.json':return False
    parts=tuple(x.casefold() for x in ref.parts[:-1])
    if parts not in files.scope_cache:
        if not parts:
            # Without a reported path, only a nonempty flat source folder is
            # unambiguous. Nested/multiple scopes need an explicit report path.
            files.scope_cache[parts]=files.parents=={files.root}
        else:
            matches={p for p in files.parents if tuple(x.casefold() for x in p.parts[-len(parts):])==parts}
            files.scope_cache[parts]=len(matches)==1
    return absence_evidence(physical_reference=ref.as_posix(),
        no_candidate=not files.get(_base_name(ref.name)),
        scope_confirmed=files.scope_cache[parts])


def _rows(report):
    wb=openpyxl.load_workbook(report,read_only=True,data_only=True)
    try:
        for ws in wb:
            if '보완 목록' not in ws.title:continue
            heads=None
            for rownum, vals in enumerate(ws.iter_rows(values_only=True),1):
                if heads is None:
                    d={str(v).strip():i for i,v in enumerate(vals) if v is not None}
                    if '보완 전' in d and '보완 후' in d and ('파일명' in d):heads=d
                    continue
                def cell(key):
                    ix=heads.get(key);return vals[ix] if ix is not None and ix<len(vals) else None
                name=cell('파일명'); old=cell('보완 전'); new=cell('보완 후')
                if not any(v is not None and str(v).strip() for v in (name,old,new,cell('오류 유형'),cell('프로퍼티'),cell('보완 항목'))):continue
                prop=cell('프로퍼티') or cell('보완 항목') or ''
                yield {'시트':ws.title,'Excel 행':rownum,'파일명':str(name or ''),'파일경로':str(cell('파일경로') or ''),
                       '오류 유형':str(cell('오류 유형') or ''),'프로퍼티':str(prop).strip(),
                       '보완 전':str(old or ''),'보완 후':str(new or '')}
    finally:wb.close()


def make_plan(report,source_folder,output_dir,exclude_missing=False,progress=None):
    report=Path(report)
    if not report.is_file():raise ValueError('④에서 생성한 보완결과서 Excel 파일을 선택하세요.')
    output_dir=Path(output_dir);output_dir.mkdir(parents=True,exist_ok=True)
    if progress: progress(0, "입력 확인 완료 · JSON 폴더 탐색 및 파일 목록 구축 중")
    index=_index_files(source_folder);rows=[];counts=Counter();json_cache={}
    if progress: progress(1, "JSON 파일 목록 구축 완료 · 검사 구문규칙 분석 중")
    rules=_array_rules(report); scalar_rules=read_string_rules(report)
    if progress: progress(2, "구문규칙 분석 완료 · 보고서 오류행 및 실제 JSON 대조 중")
    for idx,rec in enumerate(_rows(report), 1):
        if progress and (idx == 1 or idx % 500 == 0):
            progress(2, f"JSON 대조 중 · 오류행 {idx-1:,}건 검토 · {rec['파일명']}")
        record={**rec,'기존값(JSON)':'','수정값(JSON)':'','현재 상태':'','수정 승인':'','실제 파일':''}
        src,issue=_resolve(index,_file_reference(rec))
        record['처리 유형']='UPDATE_VALUE'
        record['제외 정책']='Y' if exclude_missing else 'N'
        if issue:
            if issue=='실제 파일 미발견' and can_verify_absence(attested=exclude_missing,evidence=confirmed_absent(index,rec)):
                record['처리 유형']='EXCLUDE_FILE'
                issue=ABSENCE
            else: record['처리 유형']='HOLD'
            record['현재 상태']=issue;counts[issue]+=1;rows.append(record);continue
        record['실제 파일']=str(src)
        try:
            spec=_array_spec(rules,rec)
            if _array_error(rec) and spec:
                if src not in json_cache: json_cache[src]=_read_json(src)
                parent,key=_locate(json_cache[src],rec['프로퍼티']);current=_get(parent,key)
                if _array_value_ok(current,spec):
                    record.update({'처리 유형':'ALREADY_CORRECTED','기존값(JSON)':'[]','수정값(JSON)':_jsonval(current),'현재 상태':CHECK})
                    counts[record['현재 상태']]+=1;rows.append(record);continue
                raise ValueError('필수 배열 또는 하위 항목 규칙 미충족 · 실제값 확인 필요')
            scalar=string_spec(scalar_rules,rec['시트'],rec['프로퍼티'])
            if scalar and rec['오류 유형']=='value 유효값 누락':
                if src not in json_cache: json_cache[src]=_read_json(src)
                parent,key=_locate(json_cache[src],rec['프로퍼티']);current=_get(parent,key)
                old=original_value(rec['보완 전'])
                if _existing_value_ok(current,parent,key,rec,rules,scalar_rules,old):
                    record.update({'처리 유형':'ALREADY_CORRECTED','기존값(JSON)':_jsonval(old),'수정값(JSON)':_jsonval(current),'현재 상태':CHECK})
                    counts[record['현재 상태']]+=1;rows.append(record);continue
            target=_parse_changes(rec['보완 전'],rec['보완 후'])
            if not target:raise ValueError('보완 후 상태에 이전값 → 목표값이 명확하지 않음')
            old,new=target
            if src not in json_cache:
                json_cache[src]=_read_json(src)
            obj=json_cache[src];parent,key=_locate(obj,rec['프로퍼티']);current=_get(parent,key)
            record['기존값(JSON)']=_jsonval(current)
            record['수정값(JSON)']=_jsonval(new)
            if scalar and (old!=original_value(rec['보완 전']) or not valid_string(new,scalar,parent,key) or valid_string(current,scalar,parent,key)):
                status='구문규칙 또는 기존 오류값 불일치 · 검토 필요'
            elif bool(re.match(r'^\s*\(017\)',report.name)) and not scalar:
                status='검사 허용값 규칙 미확인 · 검토 필요'
            elif current==new:status='이미 목표값과 동일 · 수정 불필요'
            elif current!=old:status='보완 전 실제값 불일치 · 검토 필요'
            elif old==new:status='동일값 · 수정 불필요'
            elif not isinstance(current,str):status='자료형 변경 가능성 · 검토 필요'
            else:status='수정 후보 · 승인 대기'
        except Exception as e:
            status='수동 확인 필요: '+str(e)[:180]
        record['현재 상태']=status;counts[status]+=1;rows.append(record)
    if progress: progress(3, f'실제 데이터 대조 및 후보 분류 완료 · 오류행 {len(rows):,}건 · 수정계획 CSV 저장 중')
    plan = output_dir / f"{_normalized_report_stem(report)}_수정계획.csv"
    _write_csv(plan, rows, COLUMNS)
    info={'전체 오류행':len(rows),'수정 후보':counts.get('수정 후보 · 승인 대기',0),
          '확인 필요':len(rows)-counts.get('수정 후보 · 승인 대기',0)-counts.get(CHECK,0)-counts.get(ABSENCE,0),
          '기존 보완 확인':counts.get(CHECK,0),'기존 파일 부재 확인':counts.get(ABSENCE,0)}
    if progress: progress(4, '수정계획 CSV 저장 완료 · 승인 연결 및 무결성 확인 중')
    return {'path':str(plan),'rows':rows,'counts':info}


def _project_id(report_file, plan_rows):
    """Prefer the report's leading project ID; fall back to the source root identifiers."""
    report_name = Path(str(report_file or '')).name
    match = re.search(r'^\s*\((\d{1,4})\)', report_name)
    if match:
        return match.group(1).zfill(3)
    found = set()
    for rec in plan_rows:
        raw = str(rec.get('실제 파일', ''))
        matches = re.findall(r'(?<!\d)(\d{3,4})\.\s*[^\\/]+', raw)
        for value in matches:
            found.add(value.zfill(3))
    if len(found) == 1:
        return next(iter(found))
    raise ValueError('사업번호를 결정할 수 없습니다. ④ 보완결과서의 파일명이 (017)... 형식인지 확인하세요.')


def _project_output_root(destination_parent, project_id):
    """Resolve the user-selected output parent without duplicating folder names.

    Default: Desktop/보완_1차/보완_1차/2.라벨링데이터_1차
    Users may select Desktop, Desktop/보완_1차, or the exact labeling folder.
    Project id is intentionally not prepended to the user-requested folder.
    """
    base = Path(destination_parent).expanduser().resolve()
    if base.name == '2.라벨링데이터_1차' and base.parent.name == '보완_1차':
        return base.parent.parent
    if base.name == '보완_1차' and base.parent.name == '보완_1차':
        return base.parent
    if base.name == '보완_1차':
        return base
    return base / '보완_1차'


def _safe_output_path(output_root, source_root, src):
    # Preserve subdirectory to avoid filename collisions, always insert _1차 before extension.
    rel=src.resolve().relative_to(Path(source_root).resolve())
    name=rel.stem if rel.stem.endswith('_1차') else rel.stem+'_1차'
    target=output_root/'보완_1차'/'2.라벨링데이터_1차'/rel.parent/(name+rel.suffix)
    return target


def _apply_approved_changes(plan_csv,source_folder,destination_parent,authorized,report_file=None,progress=None):
    if not authorized:raise ValueError('수정 승인 체크박스를 선택해 주세요.')
    source_root=Path(source_folder).resolve()
    destination_parent=Path(destination_parent).expanduser().resolve()
    if not source_root.is_dir():raise ValueError('실제 라벨링 폴더를 찾을 수 없습니다.')
    rows=_read_csv(plan_csv)
    project_id=_project_id(report_file, rows)
    destination_parent=_project_output_root(destination_parent, project_id)
    labeling_target = (destination_parent / '보완_1차' / '2.라벨링데이터_1차').resolve()
    # Selecting Desktop is valid even when the source also lives under Desktop.
    # Block only when input and actual output folders overlap.
    # A broad source root such as Desktop may contain the separate output tree.
    # This is safe when the output tree is excluded from source indexing.
    # Reject only when the selected source itself is inside the output directory.
    if source_root == labeling_target or source_root.is_relative_to(labeling_target):
        raise ValueError('원본으로 수정본 폴더를 선택했습니다. 실제 라벨링 원본 폴더를 지정하세요.')
    index=_index_files(source_root, exclude=destination_parent)

    logs=[];groups=defaultdict(list)
    rules=_array_rules(report_file) if report_file else {}
    scalar_rules=read_string_rules(report_file) if report_file else {}
    for row_no,rec in enumerate(rows,1):
        if progress and (row_no==1 or row_no%500==0): progress(1, f"JSON 승인 작업 분류 중 · {row_no-1:,}/{len(rows):,}건 확인")
        decision=rec.get('수정 승인','').strip().upper()
        kind=rec.get('처리 유형')
        state=rec.get('현재 상태')
        if kind=='EXCLUDE_FILE' and state==ABSENCE:
            if (decision=='N' and can_verify_absence(attested=rec.get('제외 정책')=='Y',evidence=confirmed_absent(index,rec))):
                logs.append({**rec,'처리 상태':EXCLUDED,'설명':'담당자 기존 삭제·제외 확인 · 실제 파일 및 경로 부재 대조 (신규 삭제 없음)'})
            continue
        if kind=='ALREADY_CORRECTED' and state==CHECK:
            src,issue=_resolve(index,_file_reference(rec))
            try:
                if decision!='N' or issue: raise ValueError(issue or '검증 전용 행 승인값 불일치')
                parent,key=_locate(_read_json(src),rec['프로퍼티']);current=_get(parent,key)
                old=json.loads(rec['기존값(JSON)'])
                if not (_existing_value_ok(current,parent,key,rec,rules,scalar_rules,old) and current==json.loads(rec['수정값(JSON)'])): raise ValueError('기존 보완값 변경 또는 규칙 불충족')
                logs.append({**rec,'처리 상태':EXISTING,'보완 전 실제값':_jsonval(old),'보완 후 실제값':_jsonval(current),'저장 파일':str(_safe_output_path(destination_parent,source_root,src)),'설명':'기존 보완값 확인 · 원본 복사 예정'})
            except Exception as e: logs.append({**rec,'처리 상태':'수정 보류','설명':str(e)})
            continue
        if decision in ('N','NO','FALSE','0','제외','보류'):continue
        if decision not in ('','Y','YES','TRUE','1','승인'):
            logs.append({**rec,'처리 상태':'수정 보류','설명':'알 수 없는 수정 승인 값: '+decision})
            continue
        if state!='수정 후보 · 승인 대기' or kind!='UPDATE_VALUE':continue
        src,issue=_resolve(index,_file_reference(rec))
        if issue:
            logs.append({**rec,'처리 상태':issue,'설명':'수정하지 않음'});continue
        groups[src].append(rec)
    success=0;written=0;created_files=[]
    if progress: progress(2, f"JSON 승인 작업 분류 완료 · 수정 대상 {len(groups):,}개 파일")
    for file_no,(src,recs) in enumerate(groups.items(),1):
        if progress and (file_no==1 or file_no%100==0 or file_no==len(groups)): progress(2, f"JSON {file_no:,}/{len(groups):,}개 · {src.name} · 이전 파일 {file_no-1:,}개 검토 완료")
        file_logs=[];obj=None;edits=[];blocked=False
        try:
            obj=_read_json(src)
            seen={}
            for rec in recs:
                if rec.get('현재 상태')!='수정 후보 · 승인 대기':
                    raise ValueError('수정 후보로 검증되지 않은 행이 승인됨')
                prop=rec.get('프로퍼티','')
                if prop in seen and seen[prop]!=rec.get('수정값(JSON)'):
                    raise ValueError('같은 위치에 상충하는 수정값')
                seen[prop]=rec.get('수정값(JSON)')
                parent,key=_locate(obj,prop);cur=_get(parent,key)
                prev=json.loads(rec['기존값(JSON)']);nxt=json.loads(rec['수정값(JSON)'])
                if cur!=prev:raise ValueError('원본값 불일치: '+prop)
                spec=string_spec(scalar_rules,rec['시트'],prop)
                if (spec and (not valid_string(nxt,spec,parent,key) or valid_string(cur,spec,parent,key))) or (project_id=='017' and not spec):
                    raise ValueError('검사 허용값 또는 기존 오류값 불일치: '+prop)
                edits.append((parent,key,nxt,rec,cur))
            for parent,key,nxt,rec,prev in edits:parent[key]=nxt
            target=_safe_output_path(destination_parent,source_root,src)
            if target.exists():raise ValueError('기존 수정본이 존재합니다(덮어쓰기 방지): '+str(target))
            # Stage and verify before replacing any file.
            target.parent.mkdir(parents=True,exist_ok=True)
            temp=target.with_name(target.name+'.tmp.'+uuid4().hex[:8])
            try:
                temp.write_text(json.dumps(obj,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
                check=_read_json(temp)
                for _,_,nxt,rec,_ in edits:
                    p,k=_locate(check,rec['프로퍼티'])
                    if _get(p,k)!=nxt:raise ValueError('수정본 재검증 실패')
                temp.replace(target)
            finally:
                if temp.exists():temp.unlink()
            written+=1
            created_files.append(str(target))
            for _,_,nxt,rec,prev in edits:
                file_logs.append({'시트':rec['시트'],'Excel 행':rec['Excel 행'],'파일명':rec['파일명'],'파일경로':rec.get('파일경로',''),
                                  '프로퍼티':rec['프로퍼티'],'처리 상태':'실제 수정·재검증 완료',
                                  '보완 전 실제값':_jsonval(prev),'보완 후 실제값':_jsonval(nxt),
                                  '저장 파일':str(target),'설명':'원본 보존 · 별도 수정본 생성'})
                success+=1
        except Exception as e:
            for rec in recs:
                file_logs.append({'시트':rec.get('시트',''),'Excel 행':rec.get('Excel 행',''),
                                  '파일명':rec.get('파일명',''),'파일경로':rec.get('파일경로',''),'프로퍼티':rec.get('프로퍼티',''),
                                  '처리 상태':'수정 보류','설명':str(e)[:250]})
        logs.extend(file_logs)
    if progress: progress(2, f'JSON 승인 작업 처리 완료 · 수정·재검증 {success:,}건 · 검증로그 저장 중')
    run_dir=destination_parent/'보완_1차'/'3.Other_1차'
    run_dir.mkdir(parents=True,exist_ok=True)
    log=run_dir/('수정검증로그_'+datetime.now().strftime('%Y%m%d_%H%M%S')+'_'+uuid4().hex[:6]+'.csv')
    _write_csv(log,logs,LOG_COLUMNS)
    for name in ('1.원천데이터_1차','2.라벨링데이터_1차'):(destination_parent/'보완_1차'/name).mkdir(parents=True,exist_ok=True)
    return {'csv':str(log),'project_id':project_id,'output_dir':str(destination_parent/'보완_1차'/'2.라벨링데이터_1차'),
            'created_files':created_files,
            'counts':{'실제 수정·재검증 완료':success,'수정본 파일':written,'수정 보류':len(logs)-success}}


def _display_value(value):
    """Values in report sentences: strings are quoted, others JSON formatted."""
    return json.dumps(value, ensure_ascii=False)


def _clean_before_status(value):
    """Only the initial error value; no duplicated rule or property description."""
    if not isinstance(value, str):
        return value
    m = re.search(
        r'검사\s*당시\s*오류\s*:\s*(.*?)(?=\s*/\s*(?:검사\s*프로퍼티|검사\s*규칙|현재\s*확인값)\s*:|$)',
        value.strip(), re.S,
    )
    if m and m.group(1).strip():
        return '검사 당시 오류: ' + m.group(1).strip().strip('"“”')
    return value


def _normalized_report_stem(name):
    """Normalize Gradio hash, duplicate download number, and previous final suffixes."""
    stem = Path(str(name)).stem
    stem = re.sub(r'^(?:[0-9a-fA-F]{8}_)+' , '', stem)
    match = re.search(r'\(\d{3,4}\)구문정확성_보완결과서_', stem)
    if match:
        stem = stem[match.start():]
    for _ in range(5):
        prev = stem
        stem = re.sub(r'\s*\(\d+\)$', '', stem)
        stem = re.sub(r'(?:_최종반영|_실제데이터수정검증반영_\d+건|_실제데이터보완완료)+$', '', stem)
        if stem == prev:
            break
    return re.sub(r'[<>:"/\\|?*]', '_', stem).strip(' ._')


def final_report_filename(report):

    name = Path(
        str(report).replace("\\", "/")
    ).name

    stem = Path(name).stem

    # Gradio 임시 해시 제거
    stem = re.sub(
        r"^(?:[0-9a-fA-F]{8}_)+",
        "",
        stem
    )

    # 사업번호, 사업명, 보완차수, 작성일 추출
    match = re.fullmatch(
        r"\((?P<project>\d{1,4})\)"
        r"(?:\(보완_\d+차\))?"
        r"(?P<body>"
        r"구문정확성_보완결과서_.+_"
        r"(?P<round>[1-9]\d*)차_"
        r"(?:\d{8}|\d{6})"
        r")"
        r"(?:"
        r"_(?:CSV재검증반영|실제데이터수정검증반영)"
        r"_\d+건"
        r"(?:_(?:\d{8}_\d{6}_)?[0-9a-fA-F]{4,32})?"
        r"|_최종반영"
        r"|_실제데이터보완완료"
        r"|\s*\(\d+\)"
        r")*",
        stem
    )

    if not match:
        raise ValueError(
            "보완결과서 파일명 형식 확인 필요: " + name
        )

    project = match.group("project").zfill(3)
    round_no = match.group("round")
    body = match.group("body")

    filename = (
        f"({project})(보완_{round_no}차)"
        f"{body}.xlsx"
    )

    if re.search(r'[<>:"/\\|?*\x00-\x1f]', filename):
        raise ValueError("지원하지 않는 파일명 문자")

    return filename


def save_final_report(workbook, report, output_dir):

    """
    표준 파일명으로 저장한다.
    동일 이름이 존재하면 별도 폴더에 저장한다.
    원본 및 기존 결과서는 덮어쓰지 않는다.
    """

    output_dir = Path(output_dir).resolve()
    output_dir.mkdir(parents=True, exist_ok=True)

    filename = final_report_filename(report)

    target = output_dir / filename

    summary = target.with_name(
        target.stem + "_검증요약.txt"
    )

    if (
        target.exists()
        or summary.exists()
        or target.resolve() == Path(report).resolve()
    ):

        run_id = (
            datetime.now().strftime("%Y%m%d_%H%M%S")
            + "_" + uuid4().hex[:8]
        )

        separate_dir = output_dir / f"최종반영_{run_id}"

        separate_dir.mkdir(
            parents=True,
            exist_ok=False
        )

        target = separate_dir / filename

    # 기존 파일 덮어쓰기 방지
    with target.open("xb") as stream:
        workbook.save(stream)

    return target


def _safe_json_file_index(root):
    """Index only corrected JSON files in a known output tree; no path guessing."""
    index = defaultdict(list)
    if root and root.is_dir():
        for p in root.rglob('*.json'):
            if not p.is_symlink() and p.stem.lower().endswith('_1차'):
                index[p.name.casefold()].append(p)
    return index


def _load_successful_logs(verified_csv):
    """Evidence from ⑤: verification log is useful but never sufficient alone."""
    out = defaultdict(list)
    if not verified_csv or not Path(verified_csv).is_file():
        return out
    for r in _read_csv(verified_csv):
        if str(r.get('처리 상태', '')).strip() != '실제 수정·재검증 완료':
            continue
        key = (Path(str(r.get('파일명', '')).replace('\\', '/')).name.casefold(),
               str(r.get('프로퍼티', '')).strip())
        out[key].append(r)
    return out


def _find_actual_corrected_file(file_name, root, index, evidence_rows):
    """Prefer ⑤ verified path if inside the correction folder, else exact filename.

    Different subdirectories can contain identical names. Never guess between them.
    """
    original_name = Path(str(file_name).replace('\\', '/')).name
    if not original_name or original_name in ('#NAME?', '#REF!'):
        return None, '파일명이 잘못되어 수정본을 특정할 수 없음'
    f = Path(original_name)
    expected_name = (f.stem if f.stem.endswith('_1차') else f.stem + '_1차') + f.suffix
    if root is None:
        return None, '수정본 저장 폴더가 설정되지 않음'
    verified = set()
    for log in evidence_rows:
        text = str(log.get('저장 파일', '')).strip()
        if not text:
            continue
        target = Path(text).expanduser()
        try:
            target = target.resolve()
            if target.is_relative_to(root) and target.name.casefold() == expected_name.casefold() and target.is_file():
                verified.add(target)
        except OSError:
            pass
    if len(verified) == 1:
        return next(iter(verified)), ''
    if len(verified) > 1:
        return None, '동일 파일명의 수정본 중복 · 확인 필요'
    matches = index.get(expected_name.casefold(), [])
    if len(matches) == 1:
        return matches[0], ''
    if len(matches) > 1:
        return None, '동일 파일명의 수정본 중복 · 확인 필요'
    return None, '수정본 파일 미발견'


def _expected_change(before, after):
    """Use only the explicit old-to-new instruction in report, never a guessed value."""
    return _parse_changes(before, after)


def finalize_excel(report, verified_csv, output_dir, corrected_dir=None, progress=None):
    """⑥: validate real corrected JSON values, and reconstruct D/E/F from truth.

    NOT just copy ④'s stale 미수정/현재 오류 재현 strings.
    The ⑤ log alone does not prove completion; always read the actual _1차.json.
    A valid corrected file without ⑤ log is labeled `수정본 값 검증 완료` rather
    than falsely stating that this application performed the modification.

    Supported: JSON single-property edit with an explicit old/new instruction.
    Missing/ambiguous files and unparseable changes remain unverified.
    """
    report = Path(report)
    if not report.is_file():
        raise ValueError('④ 보완결과서 Excel 파일이 없습니다.')
    if verified_csv and not Path(verified_csv).is_file():
        raise ValueError('⑤ 검증 로그 CSV 경로를 확인해 주세요.')
    output_dir = Path(output_dir).expanduser().resolve()
    output_dir.mkdir(parents=True, exist_ok=True)
    # Standard output_dir is .../보완_1차/3.Other_1차.
    if corrected_dir:
        label_root = Path(corrected_dir).expanduser().resolve()
    elif output_dir.name == '3.Other_1차':
        label_root = (output_dir.parent / '2.라벨링데이터_1차').resolve()
    else:
        label_root = (output_dir / '2.라벨링데이터_1차').resolve()
    if progress: progress(2, "JSON 수정본 경로 및 수정 이력 분석 중")
    index = _safe_json_file_index(label_root)
    logs = _load_successful_logs(verified_csv)
    excluded={}; existing={}; rules=_array_rules(report); scalar_rules=read_string_rules(report)
    if verified_csv and any(r.get('처리 상태') in (EXCLUDED,EXISTING) for r in _read_csv(verified_csv)):
        from dataguard_full_dataset import verify_run
        other=verify_run(report,verified_csv)
        if label_root != (other.parent/'2.라벨링데이터_1차').resolve():
            raise ValueError('제외 검증 폴더 불일치')
        approved={(r['시트'],str(r['Excel 행']),r['파일명'],r['프로퍼티']) for r in _read_csv(other/'승인된_수정계획.csv') if r.get('처리 유형')=='EXCLUDE_FILE' and r.get('제외 정책')=='Y' and ((r.get('현재 상태')==ABSENCE and r.get('수정 승인')=='N') or (r.get('현재 상태')=='수정 후보 · 승인 대기' and r.get('수정 승인')=='Y'))}
        excluded={ (r['시트'],str(r['Excel 행']),r['파일명'],r['프로퍼티']):r for r in _read_csv(verified_csv) if r.get('처리 상태')==EXCLUDED and (r['시트'],str(r['Excel 행']),r['파일명'],r['프로퍼티']) in approved}
        approved_existing={(r['시트'],str(r['Excel 행']),r['파일명'],r['프로퍼티']):r for r in _read_csv(other/'승인된_수정계획.csv') if r.get('처리 유형')=='ALREADY_CORRECTED' and ((r.get('현재 상태')==CHECK and r.get('수정 승인')=='N') or (r.get('현재 상태')=='수정 후보 · 승인 대기' and r.get('수정 승인')=='Y'))}
        existing={(r['시트'],str(r['Excel 행']),r['파일명'],r['프로퍼티']):r for r in _read_csv(verified_csv) if r.get('처리 상태')==EXISTING and (r['시트'],str(r['Excel 행']),r['파일명'],r['프로퍼티']) in approved_existing}
        exclusion_index=_index_files(label_root)
    json_cache = {}
    checked_keys = set()
    by_sheet = defaultdict(set)
    verified_rows = 0
    log_verified_keys = set()
    valid_files = set()
    counts = Counter()
    if progress: progress(2, "JSON 수정 이력 분석 완료 · 보완결과서 Excel 열기 중")
    wb = openpyxl.load_workbook(report)
    try:
        if progress: progress(3, "보완결과서 열기 완료 · JSON 실제값 및 Excel 행 대조·반영 중")
        for ws in wb:
            if '보완 목록' not in ws.title:
                continue
            # Sheet header can be on row 5 or 6 depending on the business.
            header_row = None
            cols = None
            for cells in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 15), values_only=True):
                current = {str(v).strip():i + 1 for i,v in enumerate(cells) if v is not None}
                if {'파일명', '보완 전', '보완 후'}.issubset(current) and ('프로퍼티' in current or '보완 항목' in current):
                    cols = current
                    header_row = cells[0]  # header row index assigned below
                    break
            if not cols:
                # File-level reports can use alternative headers; keep them intact.
                continue
            head_no = next(
                r for r in range(1, min(ws.max_row, 15) + 1)
                if ws.cell(r, cols['파일명']).value == '파일명' and ws.cell(r, cols['보완 후']).value == '보완 후'
            )
            name_col=cols['파일명']; prop_col=cols.get('프로퍼티',cols.get('보완 항목'))
            before_col=cols['보완 전']; after_col=cols['보완 후']; note_col=cols.get('비고')
            if progress: progress(3, f"{ws.title} · {ws.max_row-head_no:,}행 대조 중")
            for rowno in range(head_no + 1, ws.max_row + 1):
                if progress and (rowno-head_no)%500==0: progress(3, f"{ws.title} · {rowno-head_no-1:,}/{ws.max_row-head_no:,}행 대조 · 반영 {verified_rows:,}행")
                file_name=ws.cell(rowno,name_col).value
                before_cell=ws.cell(rowno,before_col)
                after_cell=ws.cell(rowno,after_col)
                if not (before_cell.value or after_cell.value or file_name or ws.cell(rowno,prop_col).value):
                    continue
                if not file_name:
                    pending_row(after_cell,ws.cell(rowno,note_col) if note_col else None,'파일명 공백')
                    counts['파일명 오류']+=1
                    continue
                if not (before_cell.value or after_cell.value):
                    pending_row(after_cell,ws.cell(rowno,note_col) if note_col else None,'④ 분석 및 검증 근거 미확인')
                    counts['목표값 불명확']+=1
                    continue
                prop=str(ws.cell(rowno,prop_col).value or '').strip()
                before=before_cell.value
                after=after_cell.value
                expected=_expected_change(before, after)
                cleaned_before=_clean_before_status(before)
                if cleaned_before != before:
                    before_cell.value=cleaned_before
                if (ws.title,str(rowno),str(file_name),prop) in excluded and confirmed_absent(exclusion_index,{'파일명':file_name,'파일경로':ws.cell(rowno,cols['파일경로']).value if '파일경로' in cols else ''}):
                    after_cell.value=final_text(Status.FILE_EXCLUDED,file_type='JSON')
                    if note_col:
                        cell=ws.cell(rowno,note_col); put_literal(cell,note_text('담당자 승인 · 최종 보완 데이터셋 미존재 확인 · 신규 삭제 아님',f'④ 참고: {cell.value}' if cell.value else None))
                    unique=('EXCLUDE_FILE',_file_reference({'파일명':file_name,'파일경로':ws.cell(rowno,cols['파일경로']).value if '파일경로' in cols else ''}).casefold(),prop)
                    checked_keys.add(unique);by_sheet[ws.title].add(unique);log_verified_keys.add(unique)
                    verified_rows+=1
                    continue
                identity=(ws.title,str(rowno),str(file_name),prop)
                if identity in existing:
                    ev=existing[identity]; target=Path(ev['저장 파일']).resolve()
                    try:
                        if not target.is_relative_to(label_root) or not target.is_file(): raise ValueError('수정본 누락')
                        if target not in json_cache: json_cache[target]=_read_json(target)
                        parent,key=_locate(json_cache[target],prop);current=_get(parent,key)
                        old=json.loads(ev['보완 전 실제값'])
                        if not _existing_value_ok(current,parent,key,{'시트':ws.title,'프로퍼티':prop},rules,scalar_rules,old) or current!=json.loads(ev['보완 후 실제값']): raise ValueError('기존 보완값 재검증 실패')
                        after_cell.value=existing_detail(final=True,array_count=len(current) if old==[] else None,old=old,current=current)
                        if note_col:
                            cell=ws.cell(rowno,note_col)
                            put_literal(cell,note_text('기존 보완 데이터의 검사 규칙 확인 · 현재 확인값: '+_jsonval(current),f'④ 참고: {cell.value}' if cell.value else None))
                        unique=(str(target).casefold(),prop,_jsonval(current));checked_keys.add(unique);by_sheet[ws.title].add(unique);log_verified_keys.add(unique);valid_files.add(str(target));verified_rows+=1
                    except Exception as e:
                        pending_row(after_cell,ws.cell(rowno,note_col) if note_col else None,'기존 보완값 재검증 실패: '+str(e)[:180])
                        counts['기존 보완값 확인 실패']+=1
                    continue
                if not expected or not prop:
                    pending_row(after_cell,ws.cell(rowno,note_col) if note_col else None,'수정계획에 기존값·수정값 또는 프로퍼티가 명확하지 않음')
                    counts['목표값 불명확'] += 1
                    continue
                old,new=expected
                before_cell.value='검사 당시 오류: ' + str(old)
                simple=f'{_display_value(old)} → {_display_value(new)}'
                if old == new:
                    pending_row(after_cell,ws.cell(rowno,note_col) if note_col else None,'기존값과 목표값이 동일 · 보완 완료 근거 미확인')
                    counts['동일값'] += 1
                    continue
                if str(file_name).strip() in ('#NAME?', '#REF!'):
                    pending_row(after_cell,ws.cell(rowno,note_col) if note_col else None,'오류 파일명 확인 필요')
                    counts['파일명 오류']+=1
                    continue
                logrows=logs.get((Path(str(file_name).replace('\\','/')).name.casefold(),prop),[])
                corrected,issue=_find_actual_corrected_file(file_name,label_root,index,logrows)
                if not corrected:
                    pending_row(after_cell,ws.cell(rowno,note_col) if note_col else None,issue)
                    counts['수정본 미확인']+=1
                    continue
                try:
                    if corrected not in json_cache:
                        json_cache[corrected]=_read_json(corrected)
                    parent,key=_locate(json_cache[corrected],prop)
                    current=_get(parent,key)
                except (OSError, KeyError, IndexError, TypeError, ValueError, json.JSONDecodeError) as e:
                    pending_row(after_cell,ws.cell(rowno,note_col) if note_col else None,'수정본 해당 프로퍼티 조회 실패: '+str(e)[:90])
                    counts['프로퍼티 조회 실패']+=1
                    continue
                spec=string_spec(scalar_rules,ws.title,prop)
                if (spec and not valid_string(current,spec,parent,key)) or (bool(re.match(r'^\s*\(017\)',report.name)) and not spec):
                    pending_row(after_cell,ws.cell(rowno,note_col) if note_col else None,'검사 허용값 재검증 실패')
                    continue
                if current != new:
                    pending_row(after_cell,ws.cell(rowno,note_col) if note_col else None,'수정본 값 불일치 · 실제값: '+_display_value(current))
                    counts['수정값 불일치']+=1
                    continue
                # Actual corrected field has been re-read and matched.
                evidence_ok=False
                for r in logrows:
                    if r.get('시트') != ws.title:
                        continue
                    if str(r.get('Excel 행')) != str(rowno):
                        continue
                    try:
                        old_log=json.loads(r.get('보완 전 실제값',''))
                        new_log=json.loads(r.get('보완 후 실제값',''))
                    except (ValueError,TypeError):
                        continue
                    text=str(r.get('저장 파일','')).strip()
                    if old_log==old and new_log==new and text and Path(text).resolve()==corrected.resolve():
                        evidence_ok=True
                        break
                if evidence_ok:
                    after_cell.value=final_text(Status.VALUE_MODIFIED,old=old,new=new)
                    if note_col:
                        cell=ws.cell(rowno,note_col); put_literal(cell,note_text('⑤ 수정 이력 및 실제 수정본 값 검증 완료',f'④ 참고: {cell.value}' if cell.value else None))
                else:
                    pending_row(after_cell,ws.cell(rowno,note_col) if note_col else None,'목표값 확인 · ⑤ 실제 수정 이력 미확인 · 보완 완료 집계 제외')
                    counts['수정 이력 미확인'] += 1
                    continue
                verified_rows+=1
                unique=(str(corrected).casefold(),prop,_jsonval(new))
                checked_keys.add(unique)
                by_sheet[ws.title].add(unique)
                valid_files.add(str(corrected))
                if evidence_ok:log_verified_keys.add(unique)
            # Update per-section total only with unique corrected items.
            if ws.cell(2,3).value=='보완 수':
                ws.cell(3,3).value=len(by_sheet[ws.title])
        if progress: progress(3, "상세 보완 목록 대조 완료 · 종합 현황 집계 중")
        kind_counts=Counter()
        for sheet,ids in by_sheet.items():
            kind='형식 오류' if '형식 보완 목록' in sheet else (
                '구조 오류(항목)' if '구조 보완 목록' in sheet else
                '구조 오류(파일)' if '파일 보완 목록' in sheet else None)
            if kind:kind_counts[kind]+=len(ids)
        for ws in wb:
            if ws.title=='데이터 그룹 보완 종합 현황' or ws.title.endswith('보완 종합 현황'):
                for cells in ws.iter_rows(min_row=1,max_col=min(ws.max_column,7)):
                    label=str(cells[0].value or '').strip()
                    if label in ('형식 오류','구조 오류(항목)','구조 오류(파일)'):
                        ws.cell(cells[0].row,6).value=kind_counts[label]
                if ws.title == '1. 보완 종합 현황' and ws.max_column >= 7:
                    for cells in ws.iter_rows(min_row=1,max_col=7):
                        label=str(cells[0].value or '').strip()
                        if label in kind_counts:
                            count=kind_counts[label]
                            ws.cell(cells[0].row,7).value=(
                                f'값 수정·파일 제외 재검증 완료 {count}건'
                                if count else '실제 수정본 보완 완료 확인 0건'
                            )
        final_summary_label(wb)
        total=len(checked_keys)
        if progress: progress(4, f"종합 현황 반영 완료 · 재검증 {total:,}건 · 최종 Excel 및 검증요약 저장 중")
        target=save_final_report(wb, report, output_dir)
        summary=target.with_name(target.stem+'_검증요약.txt')
        lines=[
            'DataGuard ⑥ 최종 보완결과서 실제 수정본 값 재검증 결과',
            f'입력 보완결과서: {report}',
            f'재검증 폴더: {label_root}',
            f'최종 결과 Excel: {target}',
            f'실제 수정본 값 확인 고유 항목: {total}건',
            f'값 확인에 성공한 Excel 행: {verified_rows}행',
            f'확인된 수정본 파일: {len(valid_files)}개',
            f'⑤ 수정 이력까지 확인된 고유 항목: {len(log_verified_keys)}건',
            '고유 보완 건수는 수정본 파일+JSON 프로퍼티+목표값의 조합 기준',
            f'승인된 파일 제외 고유 항목: {sum(k[0]=="EXCLUDE_FILE" for k in checked_keys)}건',
            '승인되지 않은 파일 미발견·실제값 불일치 행은 완료에 포함하지 않았습니다.',
        ]
        lines.extend(f'{key}: {count}행' for key,count in sorted(counts.items()))
        summary.write_text('\n'.join(lines)+'\n',encoding='utf-8-sig')
        return {'path':str(target),'counts':{sheet:len(keys) for sheet,keys in by_sheet.items()},
                'completed':total,'verified_rows':verified_rows,
                'created_file_count':len(valid_files),'verified_with_log':len(log_verified_keys),
                'summary':str(summary),'corrected_dir':str(label_root),
                'unverified_rows':sum(counts.values())}
    finally:
        wb.close()


# DataGuard V1.2 전체 데이터셋 생성 연동
def apply_complete_dataset(
    plan_csv,
    source_folder,
    destination_parent,
    authorized,
    report_file=None,
    progress=None,
):
    from dataguard_full_dataset import apply_full_dataset

    return apply_full_dataset(
        _apply_approved_changes,
        plan_csv,
        source_folder,
        destination_parent,
        authorized,
        report_file=report_file,
        mode="json",
        progress=progress,
    )


# Backward-compatible public API; never exposes the partial writer.
apply_plan = apply_complete_dataset
