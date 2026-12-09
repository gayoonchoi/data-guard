"""⑤/⑥ CSV row editor. Explicit per-operation approval; no original overwrite."""
from pathlib import Path, PurePosixPath
import csv, io, re, json, hashlib, os
from decimal import Decimal, InvalidOperation
from collections import defaultdict, Counter
from functools import lru_cache
from uuid import uuid4
import openpyxl
from dataguard_absence_policy import CHECK, ABSENCE, safe_reference, combined_reference, absence_evidence, can_verify_absence
from dataguard_output_policy import Status, final_text, completed_actions, pending_row, final_summary_label, note_text, put_literal, existing_detail, original_value
from dataguard_report_data_editor import _project_output_root, _project_id, _safe_output_path, save_final_report

def norm(v):
    return str(v if v is not None else '').strip().replace('\\', '/').casefold()


def show(v):
    if isinstance(v, float) and v.is_integer(): return str(int(v))
    return str(v) if v is not None else 'null'


def keypath(s):
    return tuple(x for x in norm(s).split('/') if x)


def number(v):
    try:
        n = Decimal(str(v))
        return n if n.is_finite() else None
    except (InvalidOperation, ValueError): return None


GROUPS = {
    1: {'개인','d1','d1개인','1개인'},
    2: {'시군구당해년도','시군구당해','시군당해','시군당해년도','d2','d2시군당해','2시군구당해년도','2시군당해'},
    3: {'시군구차년도','시군구차년','시군차년','시군차년도','d3','d3시군차년','3시군구차년도','3시군차년'},
    4: {'2024추가','2024년추가','d4','d42024추가','4.2024추가'},
    5: {'생산비','d5','d5생산비','5생산비'},
}
def clean_part(s):
    return re.sub(r'[\s_()\-.]+','',str(s).casefold())

def group_parts(s):
    out=[]
    for i,v in enumerate(keypath(s)):
        for g, aliases in GROUPS.items():
            if clean_part(v) in {clean_part(a) for a in aliases}: out.append((i,g))
    return out

class Resolver:
    def __init__(self, root):
        self.root=root.resolve(); self.index=defaultdict(list)
        from dataguard_full_dataset import scan_files
        # Fail closed on inaccessible folders and linked directories, especially for absence checks.
        for p in scan_files(self.root).values():
            if p.suffix.casefold()=='.csv':
                base=re.sub(r'_\d+차$','',p.stem,flags=re.I)
                self.index[base.casefold()].append(p)
        self.total=sum(map(len,self.index.values()))
        self.absence_scope_cache={}

    @lru_cache(maxsize=None)
    def candidates(self, parent, stem, group, requested_round):
        # Actual package: 임산물생산조사/1.데이터/개인/Chestnut.csv,
        # inspection: 임산물생산조사/개인/Chestnut/Chestnut_n.json.
        expected=group_parts(parent)
        if expected and expected[-1][1]!=group: return None,'검사 경로/시트 그룹 불일치'
        parts=keypath(parent)
        after=parts[expected[-1][0]+1:] if expected else ()
        if after and after[-1]==stem.casefold(): after=after[:-1]
        before=parts[:expected[-1][0]] if expected else ()
        paths=self.index.get(stem.casefold(),[])
        if not paths: return None,'CSV 파일 미발견 (삭제 확정 아님)'
        valid=[]
        for p in paths:
            actual=group_parts(p.parent.as_posix())
            if not actual or actual[-1][1]!=group: continue
            pp=keypath(p.parent.as_posix()); gpos=actual[-1][0]
            tail=pp[gpos+1:]
            if tail and tail[-1]==stem.casefold(): tail=tail[:-1]
            if tail!=after: continue
            # 1.데이터 is the extra physical layer verified in the package map.
            pre=tuple(x for x in pp[:gpos] if clean_part(x)!='1데이터')
            if before and pre[-len(before):]!=before:
                # Allow root itself to be the named group or a relocated data folder
                # only if remaining lineage is present; otherwise fail closed.
                continue
            m=re.search(r'_(\d+차)$',p.stem)
            if requested_round and (not m or m[1]!=requested_round): continue
            valid.append(p)
        if not valid: return None,'CSV 후보 그룹/상대경로/회차 불일치'
        if len(valid)>1: return None,'CSV 복수 후보 (자동 선택 금지)'
        return valid[0], 'CSV 경로 매칭'

    def resolve(self,e):
        if not norm(e['name']): return None,None,'파일명 공백'
        name=norm(combined_reference(e['name'],e['folder']))
        ref=safe_reference(name)
        if ref is None: return None,None,'파일 식별자/경로 확인 필요'
        if ref.suffix not in ('.json','.csv'): return None,None,'행 식별자 확장자 확인 필요'
        stem=ref.stem; round_match=re.search(r'_(\d+차)$',stem)
        if round_match: stem=stem[:round_match.start()]
        m=re.fullmatch(r'(.+)_(\d+)',stem)
        if not m or int(m[2])<1: return None,None,'CSV 행 식별자 해석 불가'
        # Supports both original report and explicit revision suffix. If both
        # original and revised file exist, do not choose one without approval.
        p,status=self.candidates(ref.parent.as_posix(),m[1],e['group'],round_match[1] if round_match else '')
        return p,int(m[2]),status


def spelling(s):
    # Only whitespace/case/underscore variants. Never fuzzy-match Sigun to Sigungu.
    return re.sub(r'[\s_]+','',str(s)).casefold()



CANDIDATE = '수정 후보 · 승인 대기'
DONE = '실제 수정·재검증 완료'
EXISTING = '기존 보완값·재검증 완료'
ABSENT = '파일 제외·재검증 완료'
COLS = ['계획ID','보고서SHA256','실제 파일','원본SHA256','그룹','작업','데이터 행','Excel 데이터 행','기존 컬럼','목표 컬럼','기존값','목표값','영향 데이터 행 수','관련 오류행 수','현재 상태','수정 승인']
LOGCOLS = ['보고서SHA256','시트','Excel 행','파일명','프로퍼티','처리 상태','설명','저장 파일','수정본SHA256','작업목록']

def digest(data): return hashlib.sha256(data).hexdigest()
def filehash(path):
    h=hashlib.sha256()
    with open(path,'rb') as f:
        for b in iter(lambda:f.read(1024*1024),b''): h.update(b)
    return h.hexdigest()

def write_table(path, rows, cols):
    with open(path,'w',encoding='utf-8-sig',newline='') as f:
        w=csv.DictWriter(f,fieldnames=cols,extrasaction='ignore'); w.writeheader(); w.writerows(rows)

def read_table(path):
    with open(path,encoding='utf-8-sig',newline='') as f: return list(csv.DictReader(f))

def read_report(report, progress=None, rules_only=False, headers=None):
    rules=defaultdict(dict); entries=[]
    w=openpyxl.load_workbook(report,read_only=True,data_only=True)
    try:
        for s in w:
            r=re.fullmatch(r'(\d+)\. 검사 구문규칙',s.title)
            m=re.fullmatch(r'(\d+)\. (파일|구조|형식) 보완 목록',s.title)
            if r:
                for row in s.iter_rows(min_row=3,values_only=True):
                    if len(row)>=12 and row[0] and not any(row[1:4]) and row[4] in ('integer','number','string','boolean','array','object','null'):
                        rules[int(r[1])][str(row[0]).strip()] = tuple(row[4:12])
            if not m or rules_only: continue
            if progress: progress(0, f"보완결과서 분석 중 · {s.title} · 오류행 {len(entries):,}건 확인")
            cols=None
            for n,row in enumerate(s.iter_rows(values_only=True),1):
                if cols is None:
                    if '파일명' in row and '보완 후' in row and '보완 전' in row:
                        cols={v:i for i,v in enumerate(row) if isinstance(v,str)}
                        if headers is not None: headers[s.title] = cols
                    continue
                def get(k):
                    v=row[cols[k]] if k in cols and cols[k]<len(row) else None
                    return str(v) if v is not None else ''
                name,prop,kind,before,after=get('파일명'),get('프로퍼티'),get('오류 유형') or get('보완 항목'),get('보완 전'),get('보완 후')
                if not any(x.strip() for x in (name,prop,kind,before,after)): continue
                entries.append((s.title,n,int(m[1]),m[2],name,get('파일경로'),kind,prop,before,after))
                if progress and len(entries) % 5000 == 0:
                    progress(0, f"보완결과서 분석 중 · {s.title} · 오류행 {len(entries):,}건 확인")
    finally: w.close()
    return rules,entries


def read_rules_only(report):
    return read_report(report, rules_only=True)


def load_csv(path):
    raw=path.read_bytes()
    encs=('utf-16',) if raw.startswith((b'\xff\xfe',b'\xfe\xff')) else ('utf-8-sig','cp949','euc-kr')
    for enc in encs:
        try: text=raw.decode(enc); break
        except UnicodeError: continue
    else: raise ValueError('인코딩 미확인')
    if enc=='utf-8-sig' and not raw.startswith(b'\xef\xbb\xbf'): enc='utf-8'
    reader=csv.reader(io.StringIO(text,newline=''),strict=True)
    header=next(reader,None)
    if not header or len(set(header))!=len(header) or any(not v.strip() for v in header) or reader.line_num!=1:
        raise ValueError('헤더 공백/중복/여러 줄 또는 없음')
    rows=[]; prev=reader.line_num
    for row in reader:
        if not row or not any(v!='' for v in row) or len(row)!=len(header) or reader.line_num-prev!=1:
            raise ValueError('빈 레코드/열 수 불일치/여러 줄 필드: 행 매핑 확인 필요')
        rows.append(row); prev=reader.line_num
    newline='\r\n' if '\r\n' in text else '\n'
    return header,rows,enc,newline,digest(raw)


def numeric_ok(v, rule):
    if not rule or rule[0] not in ('integer','number'): return False
    typ,required,valid,low,high,pattern,other,nullable=rule
    if pattern or other: return False # unsupported constraints: hold
    x=number(v)
    if x is None or (typ=='integer' and x!=x.to_integral_value()): return False
    lo,hi=number(low),number(high)
    if low is not None and lo is None or high is not None and hi is None: return False
    if lo is not None and x<lo or hi is not None and x>hi: return False
    if valid is not None and x not in [number(t.strip()) for t in str(valid).split(',')]: return False
    return True


def structure_ops(e,fields,header):
    _,_,_,_,_,_,kind,prop,before,after=e
    if kind!='정의되지 않은 Key' or not fields or not prop: return None
    keys=[x.strip() for x in prop.split(',') if x.strip()]
    ops=[]
    for k in keys:
        if k not in header or k in fields: return None
        targets=[v for v in fields if spelling(v)==spelling(k)]
        if len(targets)==1 and targets[0] not in header and f'"{k}" → "{targets[0]}" 컬럼명 변경' in after:
            ops.append(('컬럼명 변경',0,k,targets[0],'',''))
        elif not targets and f'"{k}" 컬럼 제거' in after:
            ops.append(('컬럼 제거',0,k,'','',''))
        else: return None
    return tuple(ops) if ops else None


def cell_ops(e,fields,header,row,n):
    _,_,_,_,_,_,kind,k,before,after=e
    if kind!='value 유효범위 오류' or k not in header or k not in fields: return None
    # Only an explicit numeric old -> new from stage ④; no invented target.
    m=re.fullmatch(r'\s*"?([+-]?\d+(?:\.\d+)?)"?\s*→\s*"?([+-]?\d+(?:\.\d+)?)"?\s*수정 필요\s*\(미적용\)\s*',after)
    if not m: return None
    old,new=m.groups(); actual=row[header.index(k)]
    if number(actual)!=number(old) or numeric_ok(actual,fields[k]) or not numeric_ok(new,fields[k]) or number(old)==number(new): return None
    return (('셀 수정',n,k,k,actual,new),)


def residual_proof(e, fields, header, rows, cache):
    # Structure errors concern the physical CSV header, not an individual row.
    if e[3]=='구조' and e[6]=='정의되지 않은 Key':
        keys=tuple(k.strip() for k in e[7].split(',') if k.strip())
        if keys and fields and all(k not in fields and k not in header for k in keys):
            return {'작업':'기존 구조 오류 미잔존','키':list(keys)}
    # Row numbers may shift after prior deletions. Prove the entire column
    # satisfies the numeric rule instead of relying on the current nth row.
    if e[3]=='형식' and e[6]=='value 유효범위 오류':
        k=e[7]
        if k in header and k in fields and rows:
            if k not in cache:
                i=header.index(k); cache[k]=all(numeric_ok(row[i],fields[k]) for row in rows)
            if cache[k]: return {'작업':'기존 형식 오류 미잔존','키':[k]}
    return None


def confirmed_absent(resolver, e):
    # Adapter: CSV row IDs must first identify a physical CSV and a verified
    # group/relative folder. An absent row is never an absent file.
    name=norm(combined_reference(e[4],e[5]))
    ref=safe_reference(name)
    if ref is None: return False
    stem=re.sub(r'_\d+차$','',ref.stem)
    m=re.fullmatch(r'(.+)_(\d+)',stem)
    if not m or int(m[2])<1 or ref.suffix not in ('.csv','.json'): return False
    stem=m[1]; expected=group_parts(ref.parent.as_posix())
    if not expected or expected[-1][1]!=e[2]: return False
    pos=expected[-1][0]; parts=keypath(ref.parent.as_posix()); prefix=parts[:pos]
    tail=parts[pos+1:]
    if tail and tail[-1]==stem: tail=tail[:-1]
    scope=(e[2],prefix,tail)
    if scope not in resolver.absence_scope_cache:
        matched=set()
        for paths in resolver.index.values():
            for path in paths:
                actual=group_parts(path.parent.as_posix())
                if not actual or actual[-1][1]!=e[2]: continue
                pp=keypath(path.parent.as_posix()); gp=actual[-1][0]
                pre=tuple(x for x in pp[:gp] if clean_part(x)!='1데이터')
                if prefix and pre[-len(prefix):]!=prefix: continue
                actual_tail=pp[gp+1:]
                base=re.sub(r'_\d+차$','',path.stem,flags=re.I).casefold()
                if actual_tail and actual_tail[-1]==base: actual_tail=actual_tail[:-1]
                if actual_tail==tail:
                    matched.add(pp[:gp+1]+actual_tail)
        resolver.absence_scope_cache[scope]=len(matched)==1
    physical=(ref.parent/(stem+'.csv')).as_posix()
    return absence_evidence(physical_reference=physical,
        no_candidate=not resolver.index.get(stem.casefold()),
        scope_confirmed=resolver.absence_scope_cache[scope])


def analyze(report,source_folder,progress=None,exclude_missing=False,*,prepared=None,observer=None):
    report=Path(report); root=Path(source_folder).resolve()
    if not root.is_dir(): raise ValueError('라벨링 폴더 없음')
    report_hash=filehash(report); rules,entries=prepared if prepared is not None else read_report(report, progress=progress)
    if filehash(report)!=report_hash: raise ValueError('보고서가 읽는 중 변경됨')
    if progress: progress(1, f"보고서 분석 완료 · 오류행 {len(entries):,}건 · CSV 폴더 탐색 중")
    resolver=Resolver(root); by_file=defaultdict(list); issues=Counter(); issue_examples={}; existing=defaultdict(list); absent=[]
    def hold(status,e):
        issues[status]+=1; issue_examples.setdefault(status,e[4])
        if observer: observer(e,"hold",status,None,None)
    for idx,e in enumerate(entries, 1):
        if progress and (idx == 1 or idx % 5000 == 0):
            progress(1, f"CSV 경로 매핑 중 · 오류행 {idx-1:,}/{len(entries):,}건 검토")
        s,r,g,kind,name,folder,*_=e
        if kind=='파일': hold('파일 오류 수동 확인',e); continue
        p,n,status=resolver.resolve({'name':name,'folder':folder,'group':g})
        if p is None:
            if observer and status=='CSV 파일 미발견 (삭제 확정 아님)' and confirmed_absent(resolver,e):
                observer(e,"missing",status,None,None)
            if exclude_missing and status=='CSV 파일 미발견 (삭제 확정 아님)':
                if can_verify_absence(attested=exclude_missing,evidence=confirmed_absent(resolver,e)): absent.append(e); continue
            hold(status,e); continue
        by_file[p].append((e,n))
    plans=[]; evidence={}; counts=Counter(); file_infos={}
    if progress: progress(2, f"경로 매핑 완료 · 대조 대상 CSV {len(by_file):,}개 · 실제값 대조 중")
    for file_no,(p, refs) in enumerate(sorted(by_file.items(),key=lambda x:str(x[0]).casefold()), 1):
        if progress: progress(2, f"CSV {file_no}/{len(by_file)}개 대조 중 · {p.name} · 오류행 {len(refs):,}건 (이전 파일 {file_no-1}개 검토 완료)")
        try: header,rows,enc,nl,sha=load_csv(p)
        except (OSError,ValueError,csv.Error) as ex:
            for e,n in refs: hold('CSV 읽기/행 매핑 보류: '+str(ex),e)
            continue
        groups={e[2] for e,n in refs}
        if len(groups)!=1:
            for e,n in refs: hold('그룹 충돌',e)
            continue
        g=next(iter(groups)); fields=rules.get(g,{}); proposed={}; related=Counter(); blocked=set(); proof_cache={}
        for ref_no,(e,n) in enumerate(refs, 1):
            if progress and ref_no % 5000 == 0:
                progress(2, f"CSV {file_no}/{len(by_file)}개 · {p.name} · 오류행 {ref_no-1:,}/{len(refs):,}건 검토")
            proof=residual_proof(e,fields,header,rows,proof_cache)
            if proof:
                existing[p].append((e,n,proof))
                if observer:
                    current=rows[n-1][header.index(e[7])] if e[3]=='형식' and e[7] in header and 0<n<=len(rows) else None
                    observer(e,"existing",proof,p,current)
                continue
            if n>len(rows): hold('데이터 행 범위 초과',e); continue
            ops=structure_ops(e,fields,header) if e[3]=='구조' else cell_ops(e,fields,header,rows[n-1],n)
            if not ops:
                hold('목표값/규칙/현재 오류 확인 필요',e)
                if e[3]=='구조': blocked.update(k.strip() for k in e[7].split(','))
                continue
            proposed[(e[0],e[1])]=(e,n,ops)
            related.update(ops)
        # A column change is global: hold when any in-range report row referring to it disagrees.
        invalid={op for op in related if op[1]==0 and op[2] in blocked}
        # Reject conflicting targets (including duplicate renamed headers) and cell edits on changed columns.
        by_key=defaultdict(set); targets=defaultdict(set)
        for op in related:
            by_key[(op[1],op[2])].add(op)
            if op[0]=='컬럼명 변경': targets[op[3]].add(op)
        for v in list(by_key.values())+list(targets.values()):
            if len(v)>1: invalid.update(v)
        changed={op[2] for op in related if op[1]==0}
        invalid.update(op for op in related if op[1] and op[2] in changed)
        valid_e=[]; used=Counter()
        for e,n,ops in proposed.values():
            if any(op in invalid for op in ops): hold('수정계획 충돌/일부 오류행 미확인',e); continue
            valid_e.append((e,n,ops)); used.update(ops)
            if observer: observer(e,"candidate",ops,p,None)
        rel=p.relative_to(root).as_posix(); ids={}
        for op,count in sorted(used.items()):
            action,n,oldcol,newcol,old,new=op
            pid=digest(json.dumps([rel,op],ensure_ascii=False).encode())[:24]; ids[op]=pid
            rec=dict(zip(COLS,[pid,report_hash,rel,sha,str(g),action,str(n or ''),str(n+1 if n else ''),oldcol,newcol,old,new,str(len(rows) if not n else 1),str(count),CANDIDATE,'']))
            plans.append(rec)
        evidence[p]=[(e,n,tuple(ids[op] for op in ops)) for e,n,ops in valid_e]
        file_infos[p]=(sha,rel,g)
        counts['후보 오류행']+=len(valid_e)
    # Read-only checks are visible in the plan, never executable mutation candidates.
    for p, refs in sorted(existing.items(),key=lambda x:str(x[0]).casefold()):
        sha,rel,g=file_infos[p]
        grouped=Counter((v[2]['작업'],tuple(v[2]['키'])) for v in refs)
        for (kind,keys),count in sorted(grouped.items()):
            pid=digest(json.dumps(['existing',rel,kind,keys],ensure_ascii=False).encode())[:24]
            plans.append(dict(zip(COLS,[pid,report_hash,rel,sha,str(g),kind,'','',', '.join(keys),'','','','0',str(count),CHECK,''])))
    absent_groups=defaultdict(list)
    for e in absent:
        name=norm(e[4]); ref=PurePosixPath(name); stem=re.sub(r'_\d+차$','',ref.stem); stem=re.sub(r'_\d+$','',stem)
        absent_groups[(e[2],e[5],str(ref.parent),stem)].append(e)
    for (g,folder,parent,stem),refs in sorted(absent_groups.items()):
        pid=digest(json.dumps(['absent',g,folder,parent,stem],ensure_ascii=False).encode())[:24]
        plans.append(dict(zip(COLS,[pid,report_hash,str(PurePosixPath(parent)/(stem+'.csv')),'',str(g),'기존 파일 부재 재검증','','','','','','','0',str(len(refs)),ABSENCE,''])))
    # Summary rows for unresolved report errors are not executable operations.
    for status,n in sorted(issues.items()):
        plans.append(dict(zip(COLS,[digest(status.encode())[:24],report_hash,'','','','보류','','','','','','','',str(n),status+' / 예: '+str(issue_examples[status]),''])))
    return plans,evidence,file_infos,{'전체 오류행':len(entries),'수정 후보':counts['후보 오류행'],'확인 필요':sum(issues.values()),'기존 보완 확인':sum(map(len,existing.values())),'기존 파일 부재 확인':len(absent),'수정 작업':sum(r['현재 상태']==CANDIDATE for r in plans)},report_hash,existing,absent


def make_plan(report,source_folder,output_dir,progress=None,exclude_missing=False):
    plans,_,_,counts,_,_,_=analyze(report,source_folder,progress=progress,exclude_missing=exclude_missing)
    if progress: progress(3, f"실제 데이터 대조 및 후보 분류 완료 · 오류행 {counts['전체 오류행']:,}건 · 수정계획 CSV 저장 중")
    d=Path(output_dir); d.mkdir(parents=True,exist_ok=True)
    
    from dataguard_report_data_editor import _normalized_report_stem
    
    path = d / f"{_normalized_report_stem(report)}_수정계획.csv"
    write_table(path, plans, COLS)
    if progress: progress(4, '수정계획 CSV 저장 완료 · 승인 연결 및 무결성 확인 중')
    return {'path':str(path),'rows':plans,'counts':counts}


def verify_transform(original_header,original_rows,new_header,new_rows,ops):
    rename={r['기존 컬럼']:r['목표 컬럼'] for r in ops if r['작업']=='컬럼명 변경'}
    drop={r['기존 컬럼'] for r in ops if r['작업']=='컬럼 제거'}
    edits={(int(r['데이터 행']),r['기존 컬럼']):r['목표값'] for r in ops if r['작업']=='셀 수정'}
    keep=[(i,k) for i,k in enumerate(original_header) if k not in drop]
    if new_header!=[rename.get(k,k) for i,k in keep] or len(new_header)!=len(set(new_header)) or len(original_rows)!=len(new_rows): return False
    return all(out==[edits.get((n,k),row[i]) for i,k in keep] for n,(row,out) in enumerate(zip(original_rows,new_rows),1))


def _apply_approved_changes(plan_csv,source_folder,destination_parent,authorized,report_file=None,progress=None):
    if not authorized: raise ValueError('수정 승인 체크박스를 선택하세요.')
    if not report_file: raise ValueError('④ 보완결과서가 필요합니다.')
    supplied=read_table(plan_csv)
    current,evidence,infos,counts,rhash,existing,absent=analyze(report_file,source_folder,progress=(lambda stage,text: progress(1, text)) if progress else None,exclude_missing=any(r.get('현재 상태')==ABSENCE for r in supplied))
    expected={r['계획ID']:r for r in current}
    if len(supplied)!=len(expected) or len({r.get('계획ID') for r in supplied})!=len(expected): raise ValueError('계획 행 누락/중복: 다시 생성하세요.')
    approved={}
    for row_no,r in enumerate(supplied,1):
        if progress and (row_no==1 or row_no%5000==0): progress(1, f"승인 계획 재대조 중 · {row_no-1:,}/{len(supplied):,}건 확인")
        base=expected.get(r.get('계획ID'))
        if not base or any(r.get(k)!=base[k] for k in COLS if k!='수정 승인'): raise ValueError('보고서/원본/수정계획 변경: 계획 재생성 필요 (승인 열만 편집 가능)')
        if r['수정 승인'].strip().upper()=='Y' and base['현재 상태']==CANDIDATE: approved[r['계획ID']]=base
    root=Path(source_folder).resolve(); outbase=_project_output_root(destination_parent,_project_id(report_file,[]))
    label=(outbase/'보완_1차'/'2.라벨링데이터_1차').resolve(); logdir=outbase/'보완_1차'/'3.Other_1차'
    if label==root or label.is_relative_to(root) or root.is_relative_to(label): raise ValueError('원본과 수정본 폴더를 분리하세요.')
    label.mkdir(parents=True,exist_ok=True); logdir.mkdir(parents=True,exist_ok=True)
    logs=[]; created=[]; success=0
    if progress: progress(2, f"승인 계획 재대조 완료 · 승인 작업 {len(approved):,}건 · CSV 수정 및 재검증 시작")
    for file_no,(p,evs) in enumerate(evidence.items(),1):
        if progress: progress(2, f"CSV {file_no:,}/{len(evidence):,}개 · {p.name} · 이전 파일 {file_no-1:,}개 검토 완료")
        # Do not perform half of a composite report error; operations shared with other complete rows may proceed.
        eligible={i for e,n,ids in evs if all(i in approved for i in ids) for i in ids}
        if not eligible: continue
        ops=[approved[i] for i in sorted(eligible)]
        target=_safe_output_path(outbase,root,p).resolve(); written=False
        try:
            if not target.is_relative_to(label): raise ValueError('수정본 경로 이탈')
            header,rows,enc,nl,sha=load_csv(p)
            if sha!=infos[p][0]: raise ValueError('계획 생성 후 원본 변경')
            rename={r['기존 컬럼']:r['목표 컬럼'] for r in ops if r['작업']=='컬럼명 변경'}
            drop={r['기존 컬럼'] for r in ops if r['작업']=='컬럼 제거'}
            edits={(int(r['데이터 행']),r['기존 컬럼']):r['목표값'] for r in ops if r['작업']=='셀 수정'}
            keep=[(i,k) for i,k in enumerate(header) if k not in drop]
            buf=io.StringIO(newline=''); w=csv.writer(buf,lineterminator=nl)
            w.writerow([rename.get(k,k) for i,k in keep])
            for n,row in enumerate(rows,1):
                if progress and n%5000==0: progress(2, f"CSV {file_no:,}/{len(evidence):,}개 · {p.name} · {n-1:,}/{len(rows):,}행 변환")
                w.writerow([edits.get((n,k),row[i]) for i,k in keep])
            target.parent.mkdir(parents=True,exist_ok=True)
            # Exclusive creation, never overwrite existing source or corrected file.
            with target.open('xb') as f:
                written=True; f.write(buf.getvalue().encode(enc))
            if progress: progress(2, f'CSV {file_no:,}/{len(evidence):,}개 · {p.name} · 저장본 재검증 중')
            h2,r2,_,_,sha2=load_csv(target)
            if not verify_transform(header,rows,h2,r2,ops) or filehash(p)!=sha: raise ValueError('저장 후 행/값/원본 재검증 실패')
            created.append(str(target))
            for e,n,ids in evs:
                if not all(i in eligible for i in ids): continue
                actions=[{k:approved[i][k] for k in ('작업','기존 컬럼','목표 컬럼','기존값','목표값','데이터 행')} for i in ids]
                log=dict(zip(LOGCOLS,[rhash,e[0],str(e[1]),e[4],e[7],DONE,'승인 변경 및 전체 CSV 행/비변경값 검증',str(target),sha2,json.dumps(actions,ensure_ascii=False)]))
                logs.append(log); success+=1
        except (OSError,ValueError,csv.Error) as ex:
            if written: target.unlink(missing_ok=True)
            for e,n,ids in evs:
                if all(i in eligible for i in ids): logs.append(dict(zip(LOGCOLS,[rhash,e[0],str(e[1]),e[4],e[7],'수정 보류',str(ex),'','',''])))
    existing_count=0
    rules,_entries=read_rules_only(report_file)
    for file_no,(p, refs) in enumerate(existing.items(),1):
        if progress: progress(2, f'기존 보완 상태 재검증 · CSV {file_no:,}/{len(existing):,}개 · {p.name}')
        target=_safe_output_path(outbase,root,p).resolve()
        actual=target if str(target) in created else p
        header,rows,_,_,sha=load_csv(actual)
        cache={}
        for ref_no,(e,n,proof) in enumerate(refs,1):
            if progress and ref_no%5000==0: progress(2, f'기존 보완 재검증 · {p.name} · {ref_no:,}/{len(refs):,}건')
            if residual_proof(e,rules.get(e[2],{}),header,rows,cache)!=proof: continue
            proof={**proof,'폴더':e[5],'그룹':e[2],'오류 유형':e[6]}
            if e[3]=='형식' and 0<n<=len(rows): proof['현재 참조행 값']=rows[n-1][header.index(e[7])]
            logs.append(dict(zip(LOGCOLS,[rhash,e[0],str(e[1]),e[4],e[7],EXISTING,'현재 규칙 위반 미잔존 확인 · 직접 수정 아님',str(target),sha,json.dumps([proof],ensure_ascii=False)])))
            existing_count+=1
    for e in absent:
        proof={'작업':'기존 파일 부재','폴더':e[5],'그룹':e[2],'오류 유형':e[6]}
        logs.append(dict(zip(LOGCOLS,[rhash,e[0],str(e[1]),e[4],e[7],ABSENT,'담당자 기존 삭제·제외 확인 · 실제 파일 및 경로 부재 대조 (신규 삭제 없음)','','',json.dumps([proof],ensure_ascii=False)])))
    if progress: progress(2, f'CSV 승인 작업 처리 완료 · 수정·재검증 {success:,}건 · 검증로그 저장 중')
    log=logdir/('CSV_수정검증로그_'+uuid4().hex[:10]+'.csv'); write_table(log,logs,LOGCOLS)
    return {'csv':str(log),'output_dir':str(label),'created_files':created,'counts':{'실제 수정·재검증 완료':success,'기존 보완값·재검증 완료':existing_count,'파일 제외·재검증 완료':len(absent),'수정 보류':counts['전체 오류행']-success-existing_count-len(absent)}}


@lru_cache(maxsize=4096)
def resolved_path(path):
    return Path(path).resolve()


def verify_existing_record(r,resolver,rules,cache,path_override=None):
    try:
        proof=json.loads(r['작업목록'])[0]; g=int(proof['그룹'])
        match=re.fullmatch(r'(\d+)\. (파일|구조|형식) 보완 목록',r['시트'])
        if not match or int(match[1])!=g: return False
        e=(r['시트'],int(r['Excel 행']),g,match[2],r['파일명'],proof.get('폴더',''),proof['오류 유형'],r['프로퍼티'],'','')
        p,n,status=resolver.resolve({'name':e[4],'folder':e[5],'group':g})
        if r['처리 상태']==ABSENT:
            return p is None and status=='CSV 파일 미발견 (삭제 확정 아님)' and confirmed_absent(resolver,e)
        target=resolved_path(str(path_override or r['저장 파일']))
        if p!=target or not p.is_relative_to(resolver.root): return False
        # cache one file at a time (avoid retaining all large datasets)
        if cache.get('path')!=p:
            header,rows,_,_,sha=load_csv(p); cache.clear(); cache.update(path=p,header=header,rows=rows,sha=sha,proofs={})
        if cache['sha']!=r['수정본SHA256']: return False
        expected=residual_proof(e,rules.get(g,{}),cache['header'],cache['rows'],cache['proofs'])
        return (expected is not None and all(proof.get(k)==v for k,v in expected.items())
                and ('현재 참조행 값' not in proof or (0<n<=len(cache['rows']) and proof['현재 참조행 값']==cache['rows'][n-1][cache['header'].index(e[7])])))
    except (KeyError,IndexError,TypeError,ValueError,OSError,csv.Error): return False


def finalize_excel(report,verified_csv,output_dir,progress=None):
    report=Path(report); output_dir=Path(output_dir).resolve(); output_dir.mkdir(parents=True,exist_ok=True)
    rhash=filehash(report); label=(output_dir.parent/'2.라벨링데이터_1차').resolve()
    resolved_path.cache_clear()
    by_sheet=defaultdict(dict); by_path=defaultdict(list); resolver=Resolver(label); rules,_=read_rules_only(report); check_cache={}
    with open(verified_csv,encoding='utf-8-sig',newline='') as f:
        for record_no,r in enumerate(csv.DictReader(f),1):
            if progress and record_no%5000==0: progress(2, f'CSV 기존 보완·수정 검증로그 {record_no:,}건 재대조 중')
            if r.get('처리 상태') not in (DONE,EXISTING,ABSENT): continue
            if r.get('보고서SHA256')!=rhash: raise ValueError('⑤ 검증로그와 ④ 보고서가 다릅니다.')
            if r['처리 상태'] in (EXISTING,ABSENT):
                if verify_existing_record(r,resolver,rules,check_cache):
                    k=int(r['Excel 행']); sheet=r['시트']
                    if k in by_sheet[sheet]: raise ValueError('검증 로그 행 중복')
                    by_sheet[sheet][k]=r
                continue
            p=Path(r['저장 파일']).resolve()
            if p.is_relative_to(label) and p.is_file(): by_path[p].append(r)
    for file_no,(p,records) in enumerate(by_path.items(),1):
        if progress: progress(2, f"CSV 수정본 재대조 {file_no:,}/{len(by_path):,}개 · {p.name}")
        try: header,rows,_,_,sha=load_csv(p)
        except (OSError,ValueError,csv.Error): continue
        for record_no,r in enumerate(records,1):
            if progress and record_no%5000==0: progress(2, f"CSV {file_no:,}/{len(by_path):,}개 · {p.name} · 검증로그 {record_no-1:,}/{len(records):,}행 확인")
            if sha!=r['수정본SHA256']: continue
            m=re.fullmatch(r'(\d+)\. (파일|구조|형식) 보완 목록',r['시트'])
            if not m: continue
            actual,n,_=resolver.resolve({'name':r['파일명'],'folder':'','group':int(m[1])})
            if actual!=p or n is None or n>len(rows): continue
            try: actions=json.loads(r['작업목록'])
            except (ValueError,TypeError): continue
            if not actions: continue
            def verified(a):
                k=a['기존 컬럼']; t=a['목표 컬럼']
                if a['작업']=='컬럼 제거': return k not in header
                if a['작업']=='컬럼명 변경': return k not in header and t in header
                if a['작업']=='셀 수정': return int(a['데이터 행'])==n and k in header and rows[n-1][header.index(k)]==a['목표값']
                return False
            try:
                if not all(verified(a) for a in actions): continue
            except (KeyError,ValueError,TypeError): continue
            k=int(r['Excel 행']); sheet=r['시트']
            if k in by_sheet[sheet]: raise ValueError('검증 로그 행 중복')
            by_sheet[sheet][k]=r
    del by_path
    if progress: progress(2, "CSV 수정본 재대조 완료 · 보완결과서 Excel 열기 중")
    wb=openpyxl.load_workbook(report); counts=Counter(); group_counts=Counter()
    try:
        if progress: progress(3, "보완결과서 열기 완료 · 재검증 근거와 Excel 행 대조 및 반영 중")
        for s in wb:
            m=re.fullmatch(r'(\d+)\. (파일|구조|형식) 보완 목록',s.title)
            if not m: continue
            cols=None
            for row in s.iter_rows(min_row=1,max_row=15):
                d={c.value:c.column for c in row if isinstance(c.value,str)}
                if {'파일명','보완 후','보완 전'}<=d.keys(): cols=d; break
            if not cols: continue
            if progress: progress(3, f"{s.title} · 반영 후보 {len(by_sheet[s.title]):,}행 대조 중")
            verified_rows=set()
            by_type=Counter()
            for row_no,(n,r) in enumerate(by_sheet[s.title].items(),1):
                if progress and row_no%5000==0: progress(3, f"{s.title} · 후보 {row_no-1:,}/{len(by_sheet[s.title]):,}행 대조 · 반영 {sum(counts.values()):,}건")
                if str(s.cell(n,cols['파일명']).value or '')!=r['파일명']: continue
                if str(s.cell(n,cols.get('프로퍼티',cols.get('보완 항목',1))).value or '')!=r['프로퍼티']: continue
                if r['처리 상태'] in (EXISTING,ABSENT):
                    proof=json.loads(r['작업목록'])[0]
                    if '오류 유형' in cols and str(s.cell(n,cols['오류 유형']).value or '')!=proof['오류 유형']: continue
                    s.cell(n,cols['보완 후']).value=final_text(Status.FILE_EXCLUDED,file_type='CSV') if r['처리 상태']==ABSENT else existing_detail(final=True,columns=proof.get('키') if m[2]=='구조' else None,old=original_value(s.cell(n,cols['보완 전']).value),current=proof.get('현재 참조행 값'),reference=True)
                    if '비고' in cols:
                        cell=s.cell(n,cols['비고'])
                        put_literal(cell,note_text('⑤ 수정본 재검증 및 ⑥ 수정본 해시 일치 확인' if r['처리 상태']==EXISTING else '최종 폴더에서 물리 CSV 부재 확인 · 신규 삭제 없음',f'④ 참고: {cell.value}' if cell.value else None))
                    verified_rows.add(n)
                    by_type[str(s.cell(n,cols.get('오류 유형',cols.get('보완 항목',1))).value or '')]+=1
                    counts[s.title]+=1
                    group_counts[(int(m[1]),{'파일':'구조 오류(파일)','구조':'구조 오류(항목)','형식':'형식 오류'}[m[2]])]+=1
                    continue
                # The log is a stage-⑤ artifact tied to the exact report and output hash.
                actions=json.loads(r['작업목록']); after=str(s.cell(n,cols['보완 후']).value or '')
                if not actions: continue
                if m[2]=='구조' and {a['기존 컬럼'] for a in actions}!={k.strip() for k in r['프로퍼티'].split(',') if k.strip()}: continue
                if m[2]=='형식' and (len(actions)!=1 or actions[0]['기존 컬럼']!=r['프로퍼티']): continue
                messages=[]
                for a in actions:
                    if a['작업']=='컬럼 제거' and f'"{a["기존 컬럼"]}" 컬럼 제거' in after: messages.append((Status.COLUMN_REMOVED,a['기존 컬럼'],None))
                    elif a['작업']=='컬럼명 변경' and f'"{a["기존 컬럼"]}" → "{a["목표 컬럼"]}" 컬럼명 변경' in after: messages.append((Status.COLUMN_RENAMED,a['기존 컬럼'],a['목표 컬럼']))
                    elif a['작업']=='셀 수정' and re.fullmatch(r'\s*"?([+-]?\d+(?:\.\d+)?)"?\s*→\s*"?([+-]?\d+(?:\.\d+)?)"?\s*수정 필요\s*\(미적용\)\s*',after) and number(re.search(r'([+-]?\d+(?:\.\d+)?)',after)[1])==number(a['기존값']) and number(re.search(r'→\s*"?([+-]?\d+(?:\.\d+)?)',after)[1])==number(a['목표값']): messages.append((Status.VALUE_MODIFIED,a['기존값'],a['목표값']))
                if len(messages)!=len(actions): continue
                s.cell(n,cols['보완 후']).value=completed_actions(messages)
                if '비고' in cols:
                    cell=s.cell(n,cols['비고']); put_literal(cell,note_text('⑤ 수정본 재검증 및 ⑥ 수정본 해시 일치 확인',f'④ 참고: {cell.value}' if cell.value else None))
                verified_rows.add(n)
                by_type[str(s.cell(n,cols.get('오류 유형',cols.get('보완 항목',1))).value or '')]+=1
                counts[s.title]+=1
                kind={'파일':'구조 오류(파일)','구조':'구조 오류(항목)','형식':'형식 오류'}[m[2]]
                group_counts[(int(m[1]),kind)]+=1
            # Render unverified rows from the fixed HOLD state, never from a generated completion sentence.
            # Use the same nonempty-row definition as read_rules_and_entries.
            head_no=row[0].row
            for n in range(head_no+1,s.max_row+1):
                if n in verified_rows: continue
                keys=('파일명','프로퍼티','오류 유형','보완 항목','보완 전','보완 후')
                if not any(str(s.cell(n,cols[k]).value or '').strip() for k in keys if k in cols): continue
                pending_row(s.cell(n,cols['보완 후']),s.cell(n,cols['비고']) if '비고' in cols else None,
                            '⑤·⑥ 완료 근거 미확인')
            # Count only explicitly verified rows, never phrases in a cell.
            if s.cell(2,3).value=='보완 수':
                for n in range(3,row[0].row):
                    k=s.cell(n,1).value
                    if k: s.cell(n,3).value=by_type[str(k)]
        if progress: progress(3, '상세 보완 목록 대조 완료 · 그룹별 종합 현황 집계 중')
        kinds={'구조 오류(파일)','구조 오류(항목)','형식 오류'}
        for s in wb:
            m=re.fullmatch(r'(\d+)\. 보완 종합 현황',s.title)
            if m:
                for row in s.iter_rows(max_col=7):
                    k=row[0].value
                    if k in kinds:
                        c=group_counts[(int(m[1]),k)]; row[5].value=c; row[6].value=f'수정·기존 보완 상태 재검증 완료 {c}건'
            elif s.title=='데이터 그룹 보완 종합 현황':
                g=None
                for row in s.iter_rows(max_col=6):
                    text=str(row[0].value or '')
                    if '종합' in text and re.search(r'_D\d+',text): g=0
                    elif (gm:=re.search(r'_D(\d+)',text)): g=int(gm[1])
                    if text in kinds and g is not None: row[5].value=sum(v for (i,k),v in group_counts.items() if k==text and (g==0 or g==i))
        final_summary_label(wb)
        total=sum(counts.values())
        if progress: progress(4, f"종합 현황 반영 완료 · 재검증 {total:,}건 · 최종 Excel 저장 중")
        target=save_final_report(wb, report, output_dir)
    finally: wb.close()
    return {'path':str(target),'completed':total,'counts':dict(counts)}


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
        mode="csv",
        progress=progress,
    )


# Backward-compatible public API; never exposes the partial writer.
apply_plan = apply_complete_dataset
