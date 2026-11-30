# -*- coding: utf-8 -*-
"""ChatGPT 요청문 템플릿: 로컬에서 문자열만 조립. 외부 API 호출 없음.
LangChain/Pydantic 없이 실행되며, 추후 동일한 템플릿을 LangChain에 연결할 수 있음.
"""
from __future__ import annotations

from datetime import datetime
from pathlib import Path
import re
from string import Template

PROMPT_MODES = [
    ('표준 - 검사·보완 전후 작성', 'standard'),
    ('예외/충돌 중점 - 규칙 해석 검토', 'exceptions'),
    ('코드 신뢰성 중점 - 검증·로그 강화', 'validation'),
]


def suggest_script_filename(draft_file, inspection_file=None):
    """예: (013)구문정확성_보완결과서_사업명_1차_261130.xlsx
         → (013)오류검증보완_사업명_1차_261130.py
    """
    draft_name = Path(str(draft_file or '')).name
    inspection_name = Path(str(inspection_file or '')).name
    project = re.search(r'\((\d{3})\)', draft_name) or re.search(r'\((\d{3})\)', inspection_name)
    pid = f'({project.group(1)})' if project else '(사업번호)'
    stem = Path(draft_name).stem
    stem = re.sub(r'^\s*\(\d{3}\)\s*', '', stem)
    stem = re.sub(r'^(?:구문정확성|구문적정확성|구문적합성|구문적정확성)[_\s]*', '', stem)
    stem = re.sub(r'^(?:보완결과서|검사결과서)[_\s]*', '', stem)
    stem = re.sub(r'\s*\(\d+\)\s*$', '', stem)  # Windows 중복 다운로드 (1) 등
    parsed = re.match(r'^(.*?)[_\s]+(\d+차)[_\s]*(\d{6})(?:\s*\(\d+\))?$', stem)
    if parsed:
        title, round_, day = parsed.groups()
    else:
        round_match = re.search(r'(\d+차)', stem)
        date_match = re.search(r'(\d{6})(?:\D|$)', stem)
        round_ = round_match.group(1) if round_match else '1차'
        day = date_match.group(1) if date_match else datetime.now().strftime('%y%m%d')
        title = re.sub(r'[_\s]*\d+차.*$', '', stem)
        title = re.sub(r'[_\s]*\d{6}.*$', '', title)
    title = title.strip(' _-') or '데이터명'
    title = re.sub(r'[<>:"/\\|?*\x00-\x1f]', '_', title)
    if len(title) > 90:
        title = title[:90].rstrip(' _-')
    return f'{pid}오류검증보완_{title}_{round_}_{day}.py'


EXTRA_MODES = {
    'standard': '첨부한 실제 문서와 오류유형에 따라 공통 검증 로직을 구현하세요.',
    'exceptions': '''[예외/충돌 중점]
- 검사 당시 오류와 현재 데이터 상태가 다르거나 규칙 간 충돌이 있으면 자동 수정하지 말고 근거와 검토 조건을 기록하세요.
- $.text와 $.shapes[*].text처럼 같은 키가 다른 구조에 있을 때 절대 혼동하지 마세요.
- 파일 부재, 삭제 승인/실제 이력, 보완 완료의 구분을 기록하세요.''',
    'validation': '''[신뢰성·재현성 중점]
- 파일명 모호성, 중복, 유효하지 않은 JSON, 엑셀 행 매칭 실패 사례를 테스트하세요.
- 출력 Excel의 변경 대상 외 셀·서식·시트와 입력 원본 해시 무결성을 확인하세요.
- 파일/행별 CSV 검토로그와 안전한 임시 파일 저장을 구현하세요.''',
}

BASE = Template('''아래 업무를 Windows 로컬 PC에서 실행할 **하나의 완성된 Python 파일(.py)**로 작성해 주세요.
회사 자료의 외부 공유가 허용된 경우에만 검사결과서/보완결과서/실제 샘플을 제공하겠습니다.

[반드시 사용할 Python 파일명]
$scriptname
제공하는 .py 파일 이름과 코드 상단의 실행 예제를 위 이름으로 통일해 주세요.

[업무 목적]
TTA 검사결과서의 오류 목록과 해당 사업 구문규칙에 기반하여 실제 라벨링데이터를 검사합니다.
- '보완 전'은 실제 확인한 오류값·JSON 경로·위반 규칙을 기재합니다.
- '보완 후'는 근거에 기반한 구체적인 한국어 수정 제안으로 작성합니다.
- 파일 부재는 삭제/제외 이력 확인과 구별합니다. 제안은 실제 보완 완료를 의미하지 않습니다.
- 보완결과서의 시트명·규칙 원문·셀 서식·행 순서·집계값·기타 열은 유지합니다.

[입력 경로]
1. 검사결과서 Excel: $inspection
2. 실제 라벨링데이터 폴더: $folder
3. 기존 보완결과서 Excel: $draft

[핵심 요구]
- 검사결과서의 실제 오류 목록 시트·오류 행·파일명·프로퍼티·규칙 그룹을 동적으로 파악하고 1:1 매칭.
- JSON/JSONL/TXT/CSV 등을 구별하고 JSON 최상위 $$.text와 $$.shapes[*].text를 혼동하지 않음.
- 원본 파일명 및 _1차 등의 보완차수 접미사를 안전하게 매칭; 중복 후보 시 검토 대상으로 분리.
- 기록과 현재 파일의 값이 다르면 추측하지 않고 검사 당시 상태와 현재 상태를 구분.
- 규칙이 하나의 정답을 명시한 경우가 아니면 값 생성 금지. 사업별 오류를 if/elif 하드코딩하지 않음.
- 현 라벨링 폴더에 파일이 없으면 부재와 삭제/제외 승인 이력을 별도 기록; 완료 건수 임의 증가 금지.
- 입력 Excel 및 라벨링 원본을 수정·삭제하지 않으며 결과 Excel을 별도로 저장.
- 예외 처리·검토로그·패키지 설치 안내·실행 방법 및 완전한 코드 포함.

[DataGuard 필수 실행 인자]
python "$scriptname" --inspection "검사결과서.xlsx" --data-dir "라벨링데이터_폴더" --draft "보완결과서_초안.xlsx" --output "새_보완결과서.xlsx"
argparse로 위 네 인자를 받아 --output 경로에 실제 XLSX를 생성하세요.

[선택한 프롬프트 유형]
$mode_extra

[추가 요청 / 사업별 특이사항]
$additional

**실제 첨부자료에 없는 값이나 수정 결과를 만들어내지 마세요.**
코드는 일부 발췌가 아니라 실행 가능한 Python 파일 전체로 제공하세요.
회사 업무자료를 인터넷에 자동 전송하거나 외부 LLM API를 호출하는 코드는 요구하지 않았습니다.
''')


def build_prompt(inspection, draft, folder, extra='', mode='standard'):
    inspection = str(inspection) if inspection else '[검사결과서 선택 필요]'
    draft = str(draft) if draft else '[보완결과서 선택 필요]'
    folder = str(folder).strip() if folder else '[라벨링데이터 폴더 선택 필요]'
    return BASE.substitute(
        scriptname=suggest_script_filename(draft, inspection),
        inspection=inspection, draft=draft, folder=folder,
        additional=str(extra).strip() or '없음. 실제 문서에 기반해 작성해 주세요.',
        mode_extra=EXTRA_MODES.get(mode, EXTRA_MODES['standard']),
    )
