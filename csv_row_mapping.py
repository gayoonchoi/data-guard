"""Shared explicit filename mapping policy for stage ④ (read-only)."""
from pathlib import Path
import re
import unicodedata

MODES = [('사업별 기본값 (007: CSV 행, 그 외: 개별 파일)', 'auto'),
         ('개별 파일명 직접 매칭 (JSON/TXT/CSV 등)', 'direct'),
         ('CSV 행 단위 매칭 (헤더 제외, 1부터 시작)', 'csv_row')]


def resolve_mode(inspection, mode='auto'):
    if mode not in {'auto', 'direct', 'csv_row'}:
        raise ValueError('지원하지 않는 파일명 매핑 방식입니다.')
    if mode != 'auto':
        return mode
    name = str(inspection or '').replace('\\', '/').rsplit('/', 1)[-1]
    return 'csv_row' if re.match(r'^\s*\(007\)', name) else 'direct'


def parse_reference(raw):
    text = str(raw or '').strip().strip('"').strip("'").replace('\\', '/')
    p = Path(text)
    m = re.fullmatch(r'(.+)_(\d+)', p.stem)
    if not m or p.suffix.lower() not in {'.json', '.csv'} or int(m[2]) < 1:
        return None
    return p.parent.as_posix(), m[1] + '.csv', int(m[2])


def _norm(s):
    return re.sub(r'[\s_()\-]+', '', unicodedata.normalize('NFC', str(s)).casefold())


def group_of(path):
    # Named group directories are more reliable than a bare numeric prefix.
    for part in reversed(str(path).replace('\\', '/').split('/')):
        p = _norm(part)
        if p in {'개인','d1개인','d1','1.개인','1개인'}: return 'D1'
        if p in {'시군구당해년도','시군구당해','시군당해','시군당해년도','d2','d2시군당해','2.시군당해','2.시군구당해년도','2시군구당해년도','2시군당해'}: return 'D2'
        if p in {'시군구차년도','시군구차년','시군차년','시군차년도','d3','d3시군차년','3.시군차년','3.시군구차년도','3시군구차년도','3시군차년'}: return 'D3'
        if p in {'2024추가','2024년추가','d4','d42024추가','4.2024추가'}: return 'D4'
        if p in {'생산비','d5','d5생산비','5.생산비'}: return 'D5'
    return ''


def find_csv(parent, name, index, root, group_hint=''):
    """Never select a conflicting group or a tied candidate."""
    stem = Path(name).stem
    candidates = list(index.get(name.casefold(), []))
    # Exact name preferred only after group/path filtering.
    candidates += [p for n in range(1, 11) for p in index.get(f'{stem}_{n}차.csv'.casefold(), [])]
    if not candidates:
        return None, 'CSV 파일 미발견 (삭제 확정 아님)'
    expected = group_of(parent) or group_hint
    parts = [_norm(p) for p in parent.split('/') if p not in ('', '.')]
    ranked = []
    for p in candidates:
        if p.is_symlink(): continue
        actual = group_of(p.parent)
        if expected and actual != expected:
            continue
        rel = p.relative_to(root).parent.parts
        # Crop subdirectory may be absent when the CSV is directly in its group folder.
        rp = [_norm(x) for x in rel]
        score = 0
        for a,b in zip(reversed(parts), reversed(rp)):
            if a != b: break
            score += 1
        if not expected and parts and score == 0:
            continue
        ranked.append(((score, p.name.casefold() == name.casefold()), p))
    if not ranked:
        return None, 'CSV 후보 존재 · 그룹/상대경로 불일치 또는 미확인'
    best = max(s for s,p in ranked)
    paths = [p for s,p in ranked if s == best]
    if len(paths) != 1:
        return None, f'CSV 후보 중복 {len(paths)}건 (자동 선택 금지)'
    return paths[0], 'CSV 파일 매칭'


def prompt_policy(inspection, mode='auto'):
    mode = resolve_mode(inspection, mode)
    if mode == 'direct':
        return '''[파일명 매핑 설정: 개별 파일 직접 매칭]\n- 검사결과서의 전체 상대경로와 파일명, 보완 회차 접미사를 확인합니다. 파일명 숫자를 자동으로 행 번호로 해석하지 않습니다.\n- 동명 파일의 경로가 불명확하면 자동 선택하지 않습니다.'''
    return '''[파일명 매핑 설정: CSV 행 단위 / 아래 규칙이 일반 파일 검색 규칙보다 우선]
- 검사결과서의 `Chestnut_30622.json` 등은 개별 JSON이 아닌 CSV 행 식별자입니다. 확장자 직전 마지막 `_숫자`를 분리합니다. 앞의 문자열은 CSV 파일명 후보입니다(예: Chestnut.csv).
- 첫 행은 YEAR, NO, SEX, AGE, CAREER 등의 컬럼명(헤더)입니다. 파일명 숫자 n은 헤더를 제외한 1부터 시작하는 데이터 레코드 순서입니다. Excel 행 번호 n+1, pandas iloc[n-1]입니다. 예: n=30622 → Excel 30623행, iloc[30621]. CSV reader에서 헤더를 한 번 소비한 뒤 enumerate(reader, 1)을 사용합니다.
- 빈 레코드를 제거하거나 정렬/중복제거/행 삭제하지 마세요. 빈 레코드·열 수 불일치·여러 줄 필드가 있으면 기록하고 원 검사기의 행 집계와 대조합니다. Excel 행 번호는 논리 레코드 기준이며 물리적 텍스트 줄 번호와 다를 수 있습니다. pandas 기본 빈 줄 생략 등에 주의합니다.
- 검사결과서의 전체 상대경로와 시트 그룹을 보존합니다. D1 개인, D2 시군구(당해년도), D3 시군구(차년도), D4 2024 추가, D5 생산비를 혼동하지 않습니다. 경로/그룹이 불명확하거나 동명 후보가 여러 개면 자동 선택하지 않습니다. 실제 파일명·회차명은 매핑표를 참고합니다.
- UTF-8(BOM 포함), CP949 등 인코딩을 확인하고 CSV 파일마다 한 번 읽어 필요한 행을 조회합니다. 헤더/실제값/열 수를 그대로 보존합니다. 구조 오류는 해당 그룹 구문규칙과 원본 헤더를, 형식 오류는 해당 행의 실제값을 비교합니다. 대소문자 변환이나 열 삭제를 추정하지 않습니다.
- `4_검증메타데이터/대표오류_파일매칭표.csv`의 원본 상대경로, 데이터 행 순서, Excel 행 번호, 패키지내파일명, 샘플 행 번호를 확인합니다. 대표 CSV는 원본 헤더와 일부 행만 추출한 자료이므로 샘플 내부 행 번호를 원본 행 번호로 사용하지 않습니다.
- 파일 미발견, 그룹 불일치/중복, 행 범위 초과, 빈 행, 파싱 실패, 파일명 공백을 별도 상태로 기록합니다. 미발견은 삭제 확정이 아닙니다. 추가 원본 폴더에서 가져온 값은 현재 보완 상태와 구분합니다.
- ④에서는 읽기/검증/수정 제안만 하고 CSV 원본을 수정하지 않습니다. ⑤는 CSV 전용 엔진에서 ④ 보완 후 문구와 검사 구문규칙을 대조합니다. 컬럼명 변경/제거는 파일 전체에 적용되므로 명시적 승인 Y가 필요합니다. ④의 수정값 불명확 문구는 자동 변경하지 않습니다.'''


# V1.2 전체 데이터셋 생성 정책
_prompt_policy_v11 = prompt_policy


def prompt_policy(inspection, mode="auto"):
    return _prompt_policy_v11(inspection, mode) + """

[전체 보완 데이터셋 생성 정책 - V1.2]
- ④에서는 보완결과서 작성 및 수정 제안만 수행합니다.
- ⑤에서는 승인된 오류를 실제 데이터에 수정합니다.
- 수정된 파일뿐 아니라 정상 및 보류 데이터를 모두 포함합니다.
- 모든 보완 대상 라벨링 파일은 확장자 앞에 _1차를 붙입니다.
- 원본의 상대경로, 파일 수, 데이터 행 순서를 유지합니다.
- 미확인 오류는 임의 수정하지 않고 원본값과 보류 상태를 보존합니다.
- ⑥에서는 실제 수정 이력과 수정본 재검증을 확인한 항목만
  보완 완료로 반영합니다.
- 전체 데이터셋 생성과 전체 오류 해결은 구분합니다.
"""
