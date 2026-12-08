"""Versioned report wording policy. Pure rendering; never grants approval or proves completion.
Call verified states ONLY after the engine has validated actual data and evidence.
No external API, project-specific values, or fuzzy interpretation of LLM text.
"""
from enum import Enum
import json

POLICY_VERSION = '1.2'

class Status(str, Enum):
    ALREADY_CORRECTED = 'ALREADY_CORRECTED'
    FILE_EXCLUDED = 'FILE_EXCLUDED'
    VALUE_MODIFIED = 'VALUE_MODIFIED'
    COLUMN_REMOVED = 'COLUMN_REMOVED'
    COLUMN_RENAMED = 'COLUMN_RENAMED'
    REVIEW_REQUIRED = 'REVIEW_REQUIRED'


def quoted(value):
    return json.dumps(value, ensure_ascii=False)


def action_text(status, old, new=None):
    if status == Status.VALUE_MODIFIED:
        return f'{quoted(old)} → {quoted(new)} 수정'
    if status == Status.COLUMN_REMOVED:
        return f'{quoted(old)} 컬럼 제거'
    if status == Status.COLUMN_RENAMED:
        return f'{quoted(old)} → {quoted(new)} 컬럼명 변경'
    raise ValueError('지원하지 않는 변경 유형')


def completed_actions(actions):
    """Multiple column operations on one report row share one completion suffix."""
    if not actions:
        raise ValueError('확정된 작업 없음')
    return '; '.join(action_text(*a) for a in actions) + ' 및 재검증 완료'


def final_text(status, *, old=None, new=None, file_type=None):
    if status == Status.ALREADY_CORRECTED:
        return '기존 보완 상태 확인 · 해당 오류 미잔존 (재검증 완료)'
    if status == Status.FILE_EXCLUDED:
        if file_type not in ('CSV', 'JSON'):
            raise ValueError('실제 파일 유형 확인 필요')
        return f'기존 삭제·제외 간주 (실제 {file_type} 부재 재검증 완료)'
    if status == Status.REVIEW_REQUIRED:
        return '확인 필요 (미적용 · 재검증 미완료)'
    return completed_actions([(status,old,new)])



def proposal_text(status, *, old=None, new=None):
    """Stage ④ only: render a proposal, never grant completion."""
    if status == Status.ALREADY_CORRECTED:
        return '기존 보완 상태 확인 · 재검증 필요 (미적용)'
    if status == Status.FILE_EXCLUDED:
        return '파일 미존재 · 기존 삭제·제외 확인 필요 (미적용)'
    if status == Status.REVIEW_REQUIRED:
        return '수정값 확인 필요 (미적용)'
    return action_text(status, old, new) + ' 필요 (미적용)'


def existing_detail(*, final=False, columns=None, old=None, current=None, array_count=None, reference=False):
    """Observed state, not an assertion that this run performed a modification."""
    if columns:
        detail = ', '.join(quoted(k) for k in columns) + ' 오류 컬럼 미존재 확인'
    elif array_count is not None:
        detail = f'기존 빈 배열 → 유효 배열 요소 {array_count}개 확인'
    elif current is not None and old is not None:
        if reference:
            detail = f'검사 당시 {quoted(old)} · 현재 참조행 {quoted(current)} 확인 (행 동일성 미확정)'
        else:
            detail = f'{quoted(old)} → {quoted(current)} 기존 보완값 확인'
    else:
        return final_text(Status.ALREADY_CORRECTED) if final else proposal_text(Status.ALREADY_CORRECTED)
    suffix = ' · 해당 오류 미잔존 (재검증 완료)' if final else ' · 재검증 필요 (미적용)'
    return detail + suffix


def original_value(before):
    prefix='검사 당시 오류: '
    if isinstance(before,str) and before.startswith(prefix):
        value=before[len(prefix):]
        if value and value!='확인 필요': return value
    return None


def initial_error_text(kind, prop, original):
    """Extract only a documented original error value, not the current value."""
    import re
    from decimal import Decimal, InvalidOperation
    text = str(original or '').strip()
    if kind == '정의되지 않은 Key' and str(prop or '').strip():
        return '검사 당시 오류: ' + str(prop).strip()
    m = re.fullmatch(r'검사\s*당시\s+' + re.escape(str(prop)) + r'\s*=\s*(.*?)\s*(?:/\s*위반 규칙:.*)?', text, re.S) if prop else None
    if not m:
        m = re.fullmatch(r'검사\s*당시\s*오류\s*:\s*(.*?)(?:\s*/\s*(?:검사 프로퍼티|검사 규칙|현재 확인값|위반 규칙)\s*:.*)?', text, re.S)
    value = m.group(1).strip() if m else ''
    if value.startswith('검사결과서:') or not value:
        value = '확인 필요'
    if re.fullmatch(r'[+-]?\d+\.0+', value):
        try: value = str(int(Decimal(value)))
        except InvalidOperation: pass
    return '검사 당시 오류: ' + value


def put_literal(cell, value):
    # Evidence is text, not an Excel formula, even if the input starts with '='.
    cell.value = value
    if isinstance(value, str): cell.data_type = 's'


def note_text(*parts):
    text = ' / '.join(str(x) for x in parts if x is not None and str(x).strip())
    if len(text) > 32767:
        return text[:32700] + ' … (전체 내용은 ④ 보고서 및 ⑤ 검증로그 참조)'
    return text


def pending_row(after_cell, note_cell=None, reason=None):
    """Keep free-text proposals as evidence in notes, never as final status."""
    old = after_cell.value
    if note_cell is not None:
        put_literal(note_cell, note_text(reason, f'④ 참고: {note_cell.value}' if note_cell.value else None,
                     f'④ 제안: {old}' if old and old != final_text(Status.REVIEW_REQUIRED) else None))
    put_literal(after_cell, final_text(Status.REVIEW_REQUIRED))


def final_summary_label(workbook):
    for ws in workbook:
        if ws.title == '데이터 그룹 보완 종합 현황' or ws.title.endswith('보완 종합 현황'):
            for row in ws.iter_rows(max_col=min(ws.max_column,7)):
                for cell in row:
                    if isinstance(cell.value,str) and '보완(검토 초안)' in cell.value:
                        put_literal(cell,cell.value.replace('보완(검토 초안)','보완(최종 결과)'))


PROMPT_POLICY = '''[DataGuard 표준 출력 문구 정책 v1.2 — 필수]
④는 읽기·분석·수정 제안 단계입니다. 아래 문구 중 사실에 맞는 유형만 사용하세요.
- 기존 오류 미잔존: 기존 보완 상태 확인 · 재검증 필요 (미적용). 확인된 오류 컬럼명, 실제 현재값 또는 배열 요소 수를 함께 제공하세요. 문장 형식만 표준화하며 기존값·목표값은 실제 근거에서 가져옵니다.
- 실제 파일 미발견: 파일 미존재 · 기존 삭제·제외 확인 필요 (미적용)
- 값 변경: "기존값" → "목표값" 수정 필요 (미적용)
- CSV 컬럼 제거: "기존 컬럼명" 컬럼 제거 필요 (미적용)
- CSV 컬럼명 변경: "기존 컬럼명" → "목표 컬럼명" 컬럼명 변경 필요 (미적용)
- 판단 불명확: 수정값 확인 필요 (미적용)
- 복수 CSV 컬럼 작업: 각 작업 문구를 세미콜론으로 연결하세요. 목표값은 실제 규칙에서 명확한 경우만 사용하세요.
- 보완 전: 검사 당시 오류: 실제 검사 오류값 (확인할 수 없으면 검사 당시 오류: 확인 필요)
- 현재 확인값, 배열 요소 수, 파일 매칭 근거 및 불확실성은 비고에 기록하세요. 보완 전·후에 프로퍼티나 규칙을 반복하지 마세요.
- CSV 행 식별자 부재와 실제 CSV 파일 부재는 다릅니다. 행 범위 초과·동명 후보·경로 불명확은 삭제로 판정하지 마세요.
- ④에서는 보완 완료 수를 확정하거나 원본 데이터를 변경하지 마세요. ⑤의 승인·실제 데이터 검증과 ⑥의 검증로그 확인 후에만 DataGuard 공통 출력 정책이 최종 문구를 결정합니다.
- 최종 문구(예: 재검증 완료)는 ChatGPT가 생성하는 코드에서 절대 출력하지 마세요. 새로운 상태 표현을 임의로 만들지 마세요.
- 007·013·017의 ④ 결과는 DataGuard가 원본 초안의 규칙과 실제 데이터를 다시 대조하여 문구를 표준화합니다. ChatGPT는 근거와 명확한 수정 목표만 제안하세요.
- 이 정책은 사업별 추가 요청보다 우선합니다. 기존 양식·구문규칙·오류행 순서는 유지하세요.'''
