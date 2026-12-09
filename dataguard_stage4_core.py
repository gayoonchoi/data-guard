"""DataGuard ④ common engine, plugin contract v1. No external API.
Plugin runs in the existing approved subprocess; this is NOT a security sandbox.
"""
from __future__ import annotations
import argparse
import ast
import copy
import csv
import importlib.util
import json
import re
from collections import Counter, defaultdict
from functools import lru_cache
from pathlib import Path
import openpyxl
from openpyxl.utils import get_column_letter
from dataguard_csv_report_editor import read_report, Resolver, load_csv, filehash
from dataguard_stage4_policy import _patch_sheets
from dataguard_output_policy import Status, proposal_text, initial_error_text, note_text
import dataguard_report_data_editor as je

VERSION = 1
ALLOWED_IMPORTS = {'re','json','math','decimal','collections','itertools','functools','statistics','unicodedata','typing'}
ACTIONS = {'hold','existing','value','rename_column','remove_column'}
FORBIDDEN_NAMES = {'open','exec','eval','compile','__import__','globals','locals','vars','getattr','setattr','delattr','input','breakpoint','help','dir','type','object'}
FORBIDDEN_ATTRS = {'open','write','writelines','write_text','write_bytes','unlink','remove','rename','replace','mkdir','rmdir','system','popen','connect','send','load_module','exec_module'}
# Allow common in-memory operations. Static checks do not enforce isolation.
FORBIDDEN_ATTRS -= {'replace','remove'}

def is_plugin(tree):
    return any(isinstance(n,ast.FunctionDef) and n.name=='propose' for n in tree.body) or any(isinstance(n,(ast.Assign,ast.AnnAssign)) and
               any(isinstance(t,ast.Name) and t.id=='DATAGUARD_PLUGIN_VERSION'
                   for t in (n.targets if isinstance(n,ast.Assign) else [n.target]))
               for n in tree.body)

def plugin_contract(tree):
    """Check interface, not a proof of security. Return (mode, project_id)."""
    constants={}
    defs=[]
    for n in tree.body:
        if isinstance(n,ast.Expr) and isinstance(n.value,ast.Constant) and isinstance(n.value.value,str):
            continue
        if isinstance(n,(ast.Import,ast.ImportFrom)):
            continue
        if isinstance(n,ast.Assign) and all(isinstance(t,ast.Name) for t in n.targets):
            try: value=ast.literal_eval(n.value)
            except (ValueError,TypeError): raise ValueError('플러그인 최상위는 상수·import·함수 정의만 허용')
            for t in n.targets: constants[t.id]=value
            continue
        if isinstance(n,ast.FunctionDef):
            if n.decorator_list or n.args.defaults or any(v is not None for v in n.args.kw_defaults):
                raise ValueError('플러그인 함수 데코레이터/기본 인자 금지')
            defs.append(n)
            continue
        raise ValueError('플러그인 최상위 실행문/클래스 금지')
    if type(constants.get('DATAGUARD_PLUGIN_VERSION')) is not int or constants['DATAGUARD_PLUGIN_VERSION']!=VERSION:
        raise ValueError('DATAGUARD_PLUGIN_VERSION = 1 필요')
    mode=constants.get('MAPPING_MODE')
    if mode not in ('direct','csv_row'):
        raise ValueError('MAPPING_MODE는 direct 또는 csv_row')
    project=constants.get('PROJECT_ID')
    if not isinstance(project,str) or not re.fullmatch(r'\d{3}',project):
        raise ValueError('PROJECT_ID는 세 자리 사업번호 문자열')
    f=[n for n in defs if n.name=='propose']
    if len(f)!=1 or [a.arg for a in f[0].args.args]!=['entry','rules','data'] or f[0].args.posonlyargs or f[0].args.kwonlyargs or f[0].args.vararg or f[0].args.kwarg:
        raise ValueError('def propose(entry, rules, data): 인터페이스 필요')
    for n in ast.walk(tree):
        if isinstance(n,ast.Import):
            if any(a.name not in ALLOWED_IMPORTS for a in n.names):raise ValueError('허용되지 않은 import')
        if isinstance(n,ast.ImportFrom):
            if n.level or n.module not in ALLOWED_IMPORTS|{'__future__'} or any(a.name.startswith('_') or a.name=='*' for a in n.names):
                raise ValueError('허용되지 않은 from import')
        if isinstance(n,ast.Name) and (n.id in FORBIDDEN_NAMES or n.id.startswith('__')):
            raise ValueError('플러그인 제한 이름: '+n.id)
        if isinstance(n,ast.Attribute) and (n.attr.startswith('_') or n.attr in FORBIDDEN_ATTRS):
            raise ValueError('플러그인 제한 속성: '+n.attr)
        if isinstance(n,(ast.Global,ast.Nonlocal)):
            raise ValueError('global/nonlocal 금지')
    return mode,project

def clean(value):
    return re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f]','',str(value if value is not None else ''))[:32767]

def csv_literal(value):
    if isinstance(value,str) and value.lstrip().startswith(('=','+','-','@','\t','\r')):
        return "'" + value
    return value

def norm(value):
    return str(value or '').strip().replace('\\','/').casefold()

def txt(value):
    if isinstance(value,float) and value.is_integer():return str(int(value))
    return str(value) if value is not None else ''

def read_inspection(path):
    errors=defaultdict(list); rules={}; totals={}; summaries={}
    with_workbook=openpyxl.load_workbook(path,read_only=True,data_only=True)
    try:
        for ws in with_workbook:
            m=re.fullmatch(r'(\d+)\.\s*검사\s*구문규칙',ws.title.strip())
            if m:
                rows=tuple(tuple(row) for row in ws.iter_rows(values_only=True))
                rules[int(m[1])]=rows
                continue
            m=re.fullmatch(r'(\d+)\.\s*(파일|구조|형식)\s*오류\s*목록',ws.title.strip())
            if not m:
                if '종합' in ws.title:
                    summaries[ws.title]=[[txt(v) for v in row] for row in ws.iter_rows(max_row=60,max_col=8,values_only=True) if any(v is not None for v in row)]
                continue
            group,kind=int(m[1]),m[2]; key=(group,kind); cols=None
            if key in errors:raise ValueError('검사 목록 중복: '+ws.title)
            errors[key]=[]; declared=Counter()
            for n,row in enumerate(ws.iter_rows(values_only=True),1):
                if not any(v is not None and txt(v).strip() for v in row):continue
                labels=[txt(v).strip() for v in row]
                if cols is None:
                    if '파일명' in labels and any(x in labels for x in ('검사 항목','오류 항목','오류 유형','오류 메시지')):
                        cols={v:i for i,v in enumerate(labels) if v}
                    elif n>2 and len(row)>1 and row[0] and isinstance(row[1],(float,int)):
                        declared[txt(row[0])]+=int(row[1])
                    continue
                def pick(*keys):
                    for k in keys:
                        if k in cols and cols[k]<len(row):return txt(row[cols[k]]).strip()
                    return ''
                name=pick('파일명'); folder=pick('파일경로','경로','상대경로')
                err=pick('검사 항목','오류 항목','오류 유형')
                prop=pick('검사 프로퍼티','프로퍼티')
                msg=pick('오류 메시지','오류 내용','상세 내용')
                rule=pick('검사 규칙','규칙')
                if kind=='구조' and not prop:prop=msg
                if not any((name,folder,err,prop,msg,rule)):continue
                errors[key].append(dict(sheet=ws.title,row=n,group=group,kind=kind,name=name,folder=folder,error=err,prop=prop,rule=rule,msg=msg))
            if cols is None:raise ValueError('검사 목록 헤더 없음: '+ws.title)
            totals[ws.title]={'오류행수':len(errors[key]),'상단집계':dict(declared)}
            if declared and sum(declared.values())!=len(errors[key]):print('주의: 상단집계 불일치 '+ws.title,flush=True)
    finally:with_workbook.close()
    if not errors:raise ValueError('검사 오류 목록 시트 없음')
    return errors,rules,totals,summaries

def align(inspection_errors, entries):
    """Match original inspection to draft, not only filename. Preserve draft row IDs."""
    by_group=defaultdict(list)
    for e in entries:by_group[(e[2],e[3])].append(e)
    result=[]
    for key, originals in inspection_errors.items():
        drafts=by_group.pop(key,[])
        if len(drafts)!=len(originals):raise ValueError(f'검사-초안 행수 불일치 {key}: {len(originals)}/{len(drafts)}')
        for original,d in zip(originals,drafts):
            expected=original['name']
            # Existing report_generator converts foo.txt(7) into foo_7.txt.
            if original['kind']=='형식':expected=re.sub(r'\.txt\((\d+)\)$',r'_\1.txt',expected)
            if norm(expected)!=norm(d[4]) or original['error'].strip()!=d[6].strip() or (original['kind']!='파일' and original['prop'].strip()!=d[7].strip()) or (d[5] and norm(original['folder'])!=norm(d[5])):
                raise ValueError(f'검사-초안 오류 식별 불일치: {d[0]} {d[1]} / 검사 {original["row"]}')
            result.append((original,d))
    if any(by_group.values()):raise ValueError('검사에 없는 초안 오류행 존재')
    return result

def check_rule_sheets(draft,rules,groups):
    w=openpyxl.load_workbook(draft,read_only=True,data_only=True)
    try:
        def trimmed(rows):
            seq=[list(r) for r in rows]
            for r in seq:
                while r and r[-1] in (None,''):r.pop()
            while seq and not seq[-1]:seq.pop()
            return seq
        for g in groups:
            title=f'{g}. 검사 구문규칙'
            if g not in rules or title not in w or trimmed(rules[g])!=trimmed(w[title].iter_rows(values_only=True)):
                raise ValueError('검사-초안 구문규칙 불일치: '+title)
    finally:w.close()

def render(proposal,entry,mode):
    if not isinstance(proposal,dict) or set(proposal)-{'action','old','new','detail','current'}:
        raise ValueError('플러그인 반환 형식 위반')
    action=proposal.get('action')
    if action not in ACTIONS:raise ValueError('플러그인 action 미지원')
    if action in ('rename_column','remove_column') and mode!='csv_row':raise ValueError('CSV 행 모드에서만 컬럼 제안 가능')
    detail=clean(proposal.get('detail',''))
    current=clean(proposal.get('current',''))
    if action=='hold':return 'REVIEW_REQUIRED',proposal_text(Status.REVIEW_REQUIRED),detail,current
    if not detail.strip():raise ValueError('제안 근거 없음')
    if action=='existing':return 'ALREADY_CORRECTED',proposal_text(Status.ALREADY_CORRECTED),detail,current
    old,new=proposal.get('old'),proposal.get('new')
    if not isinstance(old,str) or not old or (action!='remove_column' and (not isinstance(new,str) or not new or new==old)):
        raise ValueError('명시적인 기존값/목표값 필요')
    if action=='remove_column':new=None
    if any(ch in (old+(new or '')) for ch in ('\n','\r','"','\\')):
        raise ValueError('지원하지 않는 수정값 문자')
    status={'value':Status.VALUE_MODIFIED,'rename_column':Status.COLUMN_RENAMED,'remove_column':Status.COLUMN_REMOVED}[action]
    return 'MODIFY_REQUIRED',proposal_text(status,old=old,new=new),detail,current

def run(plugin,inspection,data_dir,draft,output):
    plugin,inspection,root,draft,output=(Path(x).resolve() for x in (plugin,inspection,data_dir,draft,output))
    if not root.is_dir() or not inspection.is_file() or not draft.is_file():raise ValueError('입력 경로 확인')
    if output.suffix.lower()!='.xlsx' or output in (inspection,draft) or output.is_relative_to(root) or output.exists():raise ValueError('별도 신규 출력 경로 필요')
    if any(x.startswith('3_대표_라벨링데이터') for x in root.parts) or (root/'3_대표_라벨링데이터').is_dir():raise ValueError('전체 실제 데이터 폴더 지정 필요')
    log=output.with_name(output.stem+'_검증로그.csv'); summary=output.with_name(output.stem+'_검증요약.json')
    if log.exists() or summary.exists():raise ValueError('출력 로그 충돌')
    source=plugin.read_text(encoding='utf-8-sig')
    mode,project=plugin_contract(ast.parse(source))
    m=re.search(r'\((\d{3})\)',inspection.name)
    if m and m[1]!=project:raise ValueError('플러그인 사업번호와 검사결과서 불일치')
    if project=='007' and mode!='csv_row' or project in ('013','017') and mode!='direct':raise ValueError('기존 사업 파일 매핑 방식 불일치')
    hs=(filehash(inspection),filehash(draft))
    errors,rules,totals,summaries=read_inspection(inspection)
    headers={}; _,draft_entries=read_report(draft,headers=headers)
    pairs=align(errors,draft_entries)
    check_rule_sheets(draft,rules,{e['group'] for e,d in pairs if e['kind']!='파일'})
    print(f'공통 엔진: {len(pairs):,} 오류행, {mode}',flush=True)
    # External module runs only here, in the approved worker subprocess.
    spec=importlib.util.spec_from_file_location('dataguard_user_plugin',plugin)
    module=importlib.util.module_from_spec(spec); spec.loader.exec_module(module)
    resolver=Resolver(root) if mode=='csv_row' else je._index_files(root)
    @lru_cache(maxsize=16)
    def read_payload(path):
        if mode=='csv_row':
            header,rows,encoding,_,_=load_csv(path)
            return {'kind':'csv','header':tuple(header),'rows':tuple(tuple(r) for r in rows),'encoding':encoding}
        return {'kind':'json','payload':je._read_json(path)}
    changes=defaultdict(dict); counts=Counter(); output.parent.mkdir(parents=True,exist_ok=True)
    with log.open('x',encoding='utf-8-sig',newline='') as f:
        writer=csv.writer(f); writer.writerow(['검사 시트','검사 Excel 행','보완 시트','보완 Excel 행','파일명','오류 유형','프로퍼티','검사 규칙','검사 당시 오류','실제 상대경로','행 번호','현재 확인값','판정','보완 후 제안','상세'])
        for i,(e,d) in enumerate(pairs,1):
            path=None; n=None; current=''; state='REVIEW_REQUIRED'; after=proposal_text(Status.REVIEW_REQUIRED); detail='파일 오류 수동 확인'
            before=initial_error_text(e['error'],e['prop'],'검사 당시 오류: '+(e['msg'] or '확인 필요'))
            if e['kind']!='파일':
                try:
                    if mode=='csv_row':
                        path,n,issue=resolver.resolve(e)
                    else:
                        path,issue=je._resolve(resolver,je._file_reference({'파일명':e['name'],'파일경로':e['folder']}))
                    if path is None:
                        detail=issue+' · 삭제 확정 아님'
                    else:
                        path=path.resolve()
                        if not path.is_relative_to(root):raise ValueError('데이터 폴더 외부 경로')
                        content=read_payload(path)
                        data=dict(content)
                        if mode=='csv_row':
                            if n is None or n>len(content['rows']):raise ValueError('CSV 행 범위 초과 · 행 동일성 확인 필요')
                            data['row_number']=n; data['row']=content['rows'][n-1]
                        else:data['payload']=copy.deepcopy(content['payload'])
                        data['relative_path']=path.relative_to(root).as_posix()
                        result=module.propose(dict(e),rules.get(e['group'],()),data)
                        state,after,detail,current=render(result,e,mode)
                        detail='플러그인 제안 · '+detail
                except Exception as exc:
                    state='REVIEW_REQUIRED';after=proposal_text(Status.REVIEW_REQUIRED);detail=f'{type(exc).__name__}: {exc}'
            counts[state]+=1
            note=clean(note_text(detail, f'현재 확인값: {current}' if current else None))
            cols=headers[d[0]]
            if not all(k in cols for k in ('보완 전','보완 후','비고')):raise ValueError('초안 출력 컬럼 누락')
            changes[d[0]][d[1]]={get_column_letter(cols[k]+1):clean(v) for k,v in [('보완 전',before),('보완 후',after),('비고',note)]}
            writer.writerow([csv_literal(v) for v in [e['sheet'],e['row'],d[0],d[1],e['name'],e['error'],e['prop'],e['rule'],e['msg'],path.relative_to(root).as_posix() if path and path.is_relative_to(root) else '',n or '',current,state,after,detail]])
            if i==1 or i%1000==0:print(f'공통 엔진 검증 제안 {i:,}/{len(pairs):,}',flush=True)
    if hs!=(filehash(inspection),filehash(draft)):raise ValueError('입력 Excel 변경')
    _patch_sheets(draft,output,changes)
    with summary.open('x',encoding='utf-8') as f:
        json.dump({'엔진버전':VERSION,'사업번호':project,'매핑방식':mode,'검사오류행수':len(pairs),'검사목록집계':totals,'검사종합현황':summaries,'판정별건수':dict(counts),'실제수정건수':0,'보완완료건수':0,'주의':'플러그인 제안 단계. 후속 표준화 및 재검증 필요.'},f,ensure_ascii=False,indent=2)
    print('공통 엔진 완료: '+json.dumps(dict(counts),ensure_ascii=False),flush=True)

def main():
    ap=argparse.ArgumentParser(description=__doc__)
    for arg in ('plugin','inspection','data-dir','draft','output'):
        ap.add_argument('--'+arg,required=True,type=Path)
    a=ap.parse_args()
    run(a.plugin,a.inspection,a.data_dir,a.draft,a.output)
if __name__=='__main__':main()
