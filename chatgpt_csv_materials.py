"""Stage ④ CSV row samples. Original files are read only; no network."""
from collections import Counter, defaultdict
from pathlib import Path
from datetime import datetime
from uuid import uuid4
import csv, io, json, hashlib, re, shutil
from csv_row_mapping import parse_reference, group_of, find_csv, prompt_policy


def read_csv_records(path):
    raw = path.read_bytes()  # one disk read per source
    encs = ('utf-16',) if raw.startswith((b'\xff\xfe', b'\xfe\xff')) else ('utf-8-sig', 'cp949')
    for enc in encs:
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    else:
        raise ValueError('CSV 인코딩 확인 필요')
    reader = csv.reader(io.StringIO(text, newline=''), strict=True)
    header = next(reader, None)
    if not header or not any(header) or len(header) < 2:
        raise ValueError('CSV 헤더/구분자 확인 필요')
    return header, reader, enc


def collect_csv_materials(inspection, draft, data_dir, output_root, *, per_group, max_groups, fallback_dir, progress=None):
    from chatgpt_material_collector import (excel_sheets, normalize_header, identify_columns,
        scan_label_folder, write_csv)
    def notify(done, message):
        if progress is not None:
            progress(done, message)
    notify(0, "라벨링 CSV 폴더 탐색 중")
    index, scanned = scan_label_folder(data_dir)
    alt_index, alt_scanned = scan_label_folder(fallback_dir) if fallback_dir else ({}, 0)
    notify(1, f"라벨링 파일 {scanned + alt_scanned:,}개 탐색 완료 · 검사 오류 목록 분석 중")
    records = []; grouped = defaultdict(list); candidates = defaultdict(list); lookup = {}; stats = Counter()
    for sheet, rows in excel_sheets(inspection):
        if '오류목록' not in normalize_header(sheet): continue
        cols = None
        for rn, cells in rows:
            if cols is None:
                c = identify_columns(cells)
                if 'filename' in c and any(k in c for k in ('kind','property','message')): cols = c
                continue
            raw = cells.get(cols['filename'], '')
            kind, prop, rule, msg = (cells.get(cols.get(k), '') for k in ('kind','property','rule','message'))
            if not any((raw,kind,prop,rule,msg)): continue
            # Skip unrelated footer text, retain actual error rows with missing filenames.
            if not raw and not (kind and (msg or prop or rule)): continue
            if raw and not kind and not (msg or prop or rule): continue
            hint = group_of(raw)
            if not hint and re.match(r'^\s*\(007\)', inspection.name):
                m = re.match(r'^(\d+)\.', sheet)
                if m and 1 <= int(m[1]) <= 5: hint = 'D'+m[1]
            key = (sheet,kind,re.sub(r'\[\d+\]', '[*]',prop),rule,msg if not prop and '구조' in sheet else '')
            ref = parse_reference(raw)
            rec = {'시트':sheet,'행번호':rn,'오류파일명':raw,'오류유형':kind,'검사프로퍼티':prop,
                   '검사규칙':rule,'검사오류메시지':msg,'데이터그룹':hint,'CSV후보명':'','데이터행순서':'',
                   'Excel행번호':'','Pandas_iloc':'','매칭상태':'','최종폴더상태':'','원본출처':'',
                   '실제파일상대경로':'','패키지내파일명':'','샘플Excel행번호':'','CSV인코딩':'','현재파일_오류재현':'미검증'}
            ix = len(records); records.append(rec)
            if len(records) % 5000 == 0:
                notify(1, f"검사 오류 목록 {len(records):,}행 분석 중")
            if key in grouped or max_groups is None or len(grouped) < max_groups: grouped[key].append(ix)
            else: stats['overflow'] += 1; key = None
            if not ref:
                rec['매칭상태'] = rec['최종폴더상태'] = '파일명 공백' if not raw else 'CSV 행 식별자 해석 실패'
                continue
            parent, name, n = ref
            rec.update({'CSV후보명':name,'데이터행순서':n,'Excel행번호':n+1,'Pandas_iloc':n-1})
            cache_key = (parent,name,hint)
            if cache_key not in lookup:
                found, status = find_csv(parent,name,index,data_dir,hint)
                alt, alt_status = (find_csv(parent,name,alt_index,fallback_dir,hint) if fallback_dir and found is None and '미발견' in status else (None,''))
                lookup[cache_key] = found,status,alt,alt_status
            found,status,alt,alt_status = lookup[cache_key]
            rec['최종폴더상태'] = status
            root = data_dir
            if found is None and alt is not None:
                found, root, status = alt, fallback_dir, '추가 원본 폴더: '+alt_status
            rec['매칭상태'] = status
            if found is None:
                if alt_status and '미발견' not in alt_status: rec['매칭상태'] = '추가 원본 폴더: '+alt_status
                continue
            rec['원본출처'] = '선택한 보완 라벨링 폴더' if root == data_dir else '검사 당시 원본 라벨링 폴더(추가 검색)'
            rec['실제파일상대경로'] = found.relative_to(root).as_posix()
            candidates[found].append((n,ix,key,root == data_dir))

    notify(2, f"검사 오류 {len(records):,}행 분석 완료 · CSV 파일 및 행 대조 중")
    project = re.search(r'\((\d{3})\)', inspection.name)
    output = output_root / f'{project[1] if project else "사업미상"}_{datetime.now():%Y%m%d_%H%M%S}_{uuid4().hex[:6]}'
    for sub in ('1_검사결과서','2_보완결과서','3_대표_라벨링데이터','4_검증메타데이터'):
        (output/sub).mkdir(parents=True, exist_ok=False)
    shutil.copy2(inspection,output/'1_검사결과서'/inspection.name)
    shutil.copy2(draft,output/'2_보완결과서'/draft.name)
    sample_data = {}; sample_ids = defaultdict(list); headers = {}
    # Per source: stream all logical records once; retain only first N valid distinct rows per type.
    for file_index, (path, refs) in enumerate(candidates.items(), 1):
        notify(2, f"CSV 파일 대조 {file_index:,}/{len(candidates):,}개 처리 중 · {len(refs):,}개 참조행")
        by_n = defaultdict(list)
        for n,ix,key,current in refs: by_n[n].append((ix,key,current))
        local = defaultdict(dict); seen = set(); enc = ''; error = None
        try:
            header, reader, enc = read_csv_records(path)
            headers[path] = header
            for n, row in enumerate(reader,1):
                if n not in by_n: continue
                status = ('CSV 행 공백' if not row else 'CSV 열 수 불일치' if len(row)!=len(header) else 'CSV 행 확인 (오류 재현 미검증)')
                for ix,key,current in by_n[n]:
                    r=records[ix]; r['매칭상태']=status; r['CSV인코딩']=enc
                    if current: r['최종폴더상태']=status
                    seen.add(ix)
                    if key is not None and row and len(row)==len(header):
                        pool=local[key]
                        # Keep earliest inspection-order references, not lowest CSV row numbers.
                        old=pool.get(n)
                        if old is None or ix < old[0]: pool[n]=(ix,row)
                        if len(pool)>per_group:
                            del pool[max(pool,key=lambda k:pool[k][0])]
        except (OSError, UnicodeError, ValueError, csv.Error) as exc:
            error = str(exc)
        for n,ix,key,current in refs:
            if error or ix not in seen:
                status = 'CSV 읽기/파싱 실패: '+error if error else 'CSV 행 번호 범위 초과'
                records[ix]['매칭상태']=status
                if current: records[ix]['최종폴더상태']=status
        if not error:
            for key,pool in local.items():
                for n,(ix,row) in pool.items():
                    sample_data[ix]=(path,n,row); sample_ids[key].append(ix)
    notify(3, f"CSV 파일·행 대조 완료 · 대표 CSV 행 추출 및 검증 자료 저장 중")
    manifest=[]; summary=[]; exports={}
    for k,(key, ids) in enumerate(grouped.items(),1):
        groupid=f'TYPE-{k:03d}'; chosen=[]; identities=set()
        for ix in sorted(sample_ids[key]):
            path,n,row=sample_data[ix]
            if (path,n) in identities: continue
            identities.add((path,n)); chosen.append(ix)
            if len(chosen)==per_group: break
        for ix in chosen:
            path,n,row=sample_data[ix]; r=records[ix]
            if (path,n) not in exports:
                tag=hashlib.sha256(str(path).encode()).hexdigest()[:10]
                sub=output/'3_대표_라벨링데이터'/(r['데이터그룹'] or '그룹미상'); sub.mkdir(exist_ok=True)
                target=sub/f'{tag}_row{n}.csv'
                with target.open('w',encoding='utf-8-sig',newline='') as f:
                    w=csv.writer(f); w.writerow(headers[path]); w.writerow(row)
                exports[path,n]=target.relative_to(output).as_posix()
            r['패키지내파일명']=exports[path,n]; r['샘플Excel행번호']=2
            manifest.append({'대표유형ID':groupid,**r})
        unresolved=[ix for ix in ids if not records[ix]['매칭상태'].startswith('CSV 행 확인')][:3]
        for ix in unresolved: manifest.append({'대표유형ID':groupid,**records[ix]})
        summary.append({'대표유형ID':groupid,'시트':key[0],'오류유형':key[1],'검사프로퍼티':key[2],
                        '검사규칙':key[3],'구조오류메시지':key[4],'오류행수':len(ids),'실제추출행수':len(chosen),'미확인참고행수':len(unresolved)})
    meta=output/'4_검증메타데이터'; fields=list(records[0]) if records else ['시트','행번호','오류파일명','매칭상태']
    manifest_path=meta/'대표오류_파일매칭표.csv'
    write_csv(manifest_path,manifest,['대표유형ID']+fields)
    write_csv(meta/'CSV_파일_행번호_매핑표.csv', (r for r in manifest if r.get('패키지내파일명')), ['대표유형ID']+fields)
    write_csv(meta/'최종보완폴더_전체오류파일_확인결과.csv', records, fields)
    write_csv(meta/'오류유형_요약.csv', summary, ['대표유형ID','시트','오류유형','검사프로퍼티','검사규칙','구조오류메시지','오류행수','실제추출행수','미확인참고행수'])
    counts=Counter(r['최종폴더상태'] for r in records)
    found_count=sum(v for k,v in counts.items() if k.startswith('CSV 행 확인'))
    missing=sum(v for k,v in counts.items() if '파일 미발견' in k)
    ambiguous=len(records)-found_count-missing
    fallback_hits=sum(1 for r in records if r['원본출처'].startswith('검사 당시') and r['매칭상태'].startswith('CSV 행 확인'))
    (meta/'수집결과.json').write_text(json.dumps({'매핑방식':'csv_row','오류행수':len(records),'대표유형수':len(grouped),'대표추출파일수':len(exports),'최종폴더상태별건수':counts,'추가원본행확인수':fallback_hits,'오류재현':'미검증'},ensure_ascii=False,indent=2),encoding='utf-8')
    if not exports:
        (output/'3_대표_라벨링데이터'/'실제_오류파일_미발견_안내.txt').write_text('대표 CSV 행 추출 0건. 전체 오류 확인결과 및 매핑 상태를 확인하세요. 미발견은 삭제 확정이 아닙니다.',encoding='utf-8')
    prompt=output/'ChatGPT_요청_프롬프트.txt'; prompt.write_text(prompt_policy(inspection,'csv_row'),encoding='utf-8-sig')
    (output/'업로드_전_보안확인.txt').write_text('회사/TTA 외부 공유 승인 및 개인정보·기밀 검토 후에만 업로드하세요. CSV 샘플은 일부 행이며 실제 오류 재현은 미검증입니다. 원본은 수정하지 않았습니다.',encoding='utf-8')
    notify(4, '대표 CSV 및 검증 자료 저장 완료 · 최종 요청 프롬프트 작성 중')
    return {'folder':output,'inspection_errors':len(records),'group_count':len(grouped),'sample_files':len(exports),'scanned_files':scanned,'fallback_scanned':alt_scanned,'fallback_hit':fallback_hits,'unmatched_count':len(records)-found_count,'group_limit_skipped':stats['overflow'],'manifest':manifest_path,'prompt':prompt,'reconciled_deleted_rows':0,'checked_error_rows':len(records),'missing_error_rows':missing,'ambiguous_error_rows':ambiguous,'mapping_mode':'csv_row','valid_error_rows':found_count}
