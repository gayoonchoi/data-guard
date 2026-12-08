"""Trusted local stage-④ output gate for the 007/013 Golden Dataset workflows.
Read original rule sheets and actual data. The generated workbook is only a
source of proposals, not a source of truth. Never mutate labeling files.
"""
from collections import Counter, defaultdict
from pathlib import Path
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape
import json, posixpath, re, zipfile
from openpyxl.utils import get_column_letter
from dataguard_output_policy import Status, proposal_text, initial_error_text, note_text, POLICY_VERSION, existing_detail, original_value


def _patch_sheets(template, target, updates):
    """Preserve rule sheets, styles and unrelated ZIP members byte for byte."""
    ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    relns='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    row_pattern=re.compile(rb'<row\b[^>]*(?<!/)>.*?</row>',re.S)
    cell_pattern=re.compile(rb'<c\b[^>]*(?<!/)>.*?</c>|<c\b[^>]*/>',re.S)
    row_id=re.compile(rb'\br="(\d+)"'); cell_id=re.compile(rb'\br="([A-Z]+)(\d+)"')
    typ=re.compile(rb'\s+t="[^"]*"')
    def patch(raw, changes):
        seen=set()
        def row_sub(m):
            b=m.group(); rm=row_id.search(b.split(b'>',1)[0])
            if not rm:return b
            n=int(rm[1]); values=changes.get(n)
            if not values:return b
            found=set()
            def cell_sub(cm):
                cell=cm.group(); attrs=cell.split(b'>',1)[0]; cr=cell_id.search(attrs)
                if not cr:return cell
                col=cr[1].decode('ascii')
                if col not in values:return cell
                if int(cr[2])!=n or col in found or re.search(rb'<f(?:\s|/|>)',cell):raise ValueError(f'표준 출력 셀/수식 충돌: {col}{n}')
                found.add(col); attrs=typ.sub(b'',attrs.rstrip(b'/'))
                val=escape(values[col]).encode('utf-8')
                return attrs+b' t="inlineStr"><is><t xml:space="preserve">'+val+b'</t></is></c>'
            result=cell_pattern.sub(cell_sub,b)
            # Generated draft templates normally have pre-existing styled D/E/F cells.
            # Fail closed if the layout differs; never silently omit a row.
            if found!=set(values):raise ValueError(f'표준 출력 셀 누락: {n} / {set(values)-found}')
            seen.add(n);return result
        result=row_pattern.sub(row_sub,raw)
        if seen!=set(changes):raise ValueError('표준 출력 XML 행 매핑 불일치')
        return result
    with zipfile.ZipFile(template) as src:
        book=ET.fromstring(src.read('xl/workbook.xml')); rels=ET.fromstring(src.read('xl/_rels/workbook.xml.rels'))
        relmap={r.attrib['Id']:r.attrib['Target'] for r in rels}; paths={}
        for sh in book.findall(f'{{{ns}}}sheets/{{{ns}}}sheet'):
            if sh.attrib['name'] not in updates:continue
            t=relmap[sh.attrib[f'{{{relns}}}id']]; path=t.lstrip('/') if t.startswith('/') else posixpath.normpath(posixpath.join('xl',t))
            paths[path]=updates[sh.attrib['name']]
        if len(paths)!=len(updates):raise ValueError('표준 출력 시트 매핑 실패')
        with zipfile.ZipFile(target,'x',compression=zipfile.ZIP_DEFLATED) as dst:
            for info in src.infolist():
                raw=src.read(info.filename)
                if info.filename in paths:raw=patch(raw,paths[info.filename])
                elif info.filename=='xl/sharedStrings.xml' and paths:
                    raw=re.sub(rb'(<sst\b[^>]*?)\s+count="\d+"',rb'\1',raw,count=1)
                dst.writestr(info,raw)
    with zipfile.ZipFile(target) as z:
        if z.testzip() is not None:raise ValueError('표준 출력 XLSX 무결성 실패')


def normalize_report(draft, generated, target, source, mode, progress=None):
    from dataguard_csv_report_editor import read_report, analyze, filehash
    draft,generated,target,source=map(Path,(draft,generated,target,source))
    if target.resolve() in (draft.resolve(),generated.resolve()) or target.exists() or target.resolve().is_relative_to(source.resolve()):
        raise ValueError('표준화 출력은 별도의 새 파일이어야 합니다.')
    report_sha=filehash(draft); generated_sha=filehash(generated)
    headers={}; rules,base=read_report(draft,headers=headers)
    _,proposals=read_report(generated)
    if [e[:8] for e in base]!=[e[:8] for e in proposals]:
        raise ValueError('④ Python 결과의 오류행/그룹/파일명/프로퍼티가 ③ 초안과 다릅니다. 원래 행을 유지하여 코드를 다시 생성하세요.')
    if not base:
        import shutil
        shutil.copyfile(draft,target)
        return {'count':0,'counts':{},'policy':POLICY_VERSION}
    if mode=='csv_row' and any(not rules.get(e[2]) for e in base if e[3] in ('구조','형식')):
        raise ValueError('③ 원본 초안의 검사 구문규칙을 읽을 수 없습니다. ③ 초안을 다시 확인하세요.')
    # Ignore generated before text; it often repeats error type or substitutes current values.
    entries=[(*b[:8],initial_error_text(b[6],b[7],b[8]),p[9]) for b,p in zip(base,proposals)]
    del base, proposals
    updates=defaultdict(dict); counts=Counter(); decisions={}
    def record(e,state,after,detail):
        key=(e[0],e[1]); decisions[key]=(state,after,detail)
    def observe(e,state,detail,path,current):
        key=(e[0],e[1]); rel=path.relative_to(source.resolve()).as_posix() if path else None
        if state=='missing':
            record(e,'FILE_MISSING',proposal_text(Status.FILE_EXCLUDED),note_text('실제 CSV 미발견 · 삭제 이력 확인 필요',f'D{e[2]}'));return
        if state=='hold':
            if key in decisions and decisions[key][0]=='FILE_MISSING':return
            record(e,'REVIEW_REQUIRED',proposal_text(Status.REVIEW_REQUIRED),note_text(f'D{e[2]}',detail));return
        if state=='existing':
            proof='오류 컬럼 헤더 부재 및 검사 규칙 대조' if e[3]=='구조' else '해당 컬럼 전체 검사 범위 충족'
            record(e,'ALREADY_CORRECTED',existing_detail(columns=detail['키'] if e[3]=='구조' else None,old=original_value(e[8]),current=current,reference=True),note_text(f'D{e[2]}',rel,proof, f'현재 참조행 값: {current} (원래 행 동일성 미확정)' if current is not None else None));return
        ops=[]
        for action,n,k,t,old,new in detail:
            status={'컬럼 제거':Status.COLUMN_REMOVED,'컬럼명 변경':Status.COLUMN_RENAMED,'셀 수정':Status.VALUE_MODIFIED}[action]
            ops.append(proposal_text(status,old=old if n else k,new=new if n else t))
        record(e,'MODIFY_REQUIRED','; '.join(ops),note_text(f'D{e[2]}',rel,'구문규칙·현재 오류값 대조 · 승인 및 재검증 필요'))
    if mode=='csv_row':
        analyze(draft,source,progress=progress,prepared=(rules,entries),observer=observe)
    elif mode=='direct':
        import dataguard_report_data_editor as je
        from dataguard_value_rules import read_string_rules, string_spec, valid_string, select_target
        index=je._index_files(source); array_rules=je._array_rules(draft); string_rules=read_string_rules(draft); cache={}
        for idx,e in enumerate(entries,1):
            if progress and (idx==1 or idx%500==0):progress(2,f'JSON 규칙 대조 · {idx:,}/{len(entries):,}행')
            if not e[4].strip():record(e,'REVIEW_REQUIRED',proposal_text(Status.REVIEW_REQUIRED),'파일명 공백');continue
            ref={'파일명':e[4],'파일경로':e[5]}
            name=je._file_reference(ref)
            src,issue=je._resolve(index,name)
            if issue:
                if issue=='실제 파일 미발견' and je.confirmed_absent(index,ref):
                    record(e,'FILE_MISSING',proposal_text(Status.FILE_EXCLUDED),'실제 JSON 미발견 · 최종 폴더 및 삭제·제외 이력 확인 필요')
                else:record(e,'REVIEW_REQUIRED',proposal_text(Status.REVIEW_REQUIRED),issue)
                continue
            rec={'시트':e[0],'오류 유형':e[6],'프로퍼티':e[7],'보완 전':e[8],'보완 후':e[9]}
            try:
                if src not in cache:cache[src]=je._read_json(src)
                parent,key=je._locate(cache[src],e[7]);current=je._get(parent,key)
                spec=je._array_spec(array_rules,rec)
                if je._array_error(rec) and spec and je._array_value_ok(current,spec):
                    record(e,'ALREADY_CORRECTED',existing_detail(array_count=len(current)),f'배열 요소 {len(current)}개 · 검사 배열 및 하위 항목 규칙 충족');continue
                scalar=string_spec(string_rules,e[0],e[7]); old=original_value(e[8]); proposed=je._parse_changes(e[8],e[9])
                if scalar and old is not None and isinstance(current,str) and e[6]=='value 유효값 누락':
                    if old not in scalar[0] and valid_string(current,scalar,parent,key):
                        record(e,'ALREADY_CORRECTED',existing_detail(old=old,current=current),note_text('검사 유효값 및 현재 실제값 확인',f'현재 확인값: {current}'));continue
                    if current==old and not valid_string(current,scalar,parent,key):
                        new=select_target(scalar,parent,key,proposed[1] if proposed and proposed[0]==old else None)
                        if new is not None and new!=old and not any(ch in old+new for ch in ('"','\\','\n','\r')):
                            record(e,'MODIFY_REQUIRED',proposal_text(Status.VALUE_MODIFIED,old=old,new=new),note_text('현재 오류값과 검사 허용값 대조 · 승인 및 재검증 필요',f'현재 확인값: {current}'));continue
                record(e,'REVIEW_REQUIRED',proposal_text(Status.REVIEW_REQUIRED),'구문규칙 또는 수정 목표값 확인 필요')
            except (ValueError,KeyError,TypeError,IndexError,OSError) as exc:
                record(e,'REVIEW_REQUIRED',proposal_text(Status.REVIEW_REQUIRED),note_text('실제값 또는 프로퍼티 확인 필요',str(exc)[:120]))
    else:raise ValueError('지원하지 않는 표준화 방식')
    if len(decisions)!=len(entries):raise ValueError('④ 표준화 결과 누락')
    for e in entries:
        state,after,detail=decisions[(e[0],e[1])]; counts[state]+=1
        cols=headers[e[0]]; values={'보완 전':e[8],'보완 후':after,'비고':detail}
        updates[e[0]][e[1]]={get_column_letter(cols[k]+1):note_text(v) for k,v in values.items() if k in cols}
    if progress:progress(3,f'표준 문구 {len(entries):,}건 확정 · 원본 초안 양식으로 저장 중')
    if filehash(draft)!=report_sha or filehash(generated)!=generated_sha:raise ValueError('표준화 중 입력 보고서 변경')
    _patch_sheets(draft,target,updates)
    return {'count':len(entries),'counts':dict(counts),'policy':POLICY_VERSION}
