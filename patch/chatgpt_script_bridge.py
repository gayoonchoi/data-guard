"""DataGuard ChatGPT 작성 코드 전달·실행 도우미.

기존 ①~⑤ 코드와 분리된 선택 기능입니다. ChatGPT API를 호출하지 않습니다.
사용자가 제공한 .py를 로컬에서 실행할 때는 명시적 검토/동의를 요구합니다.
Python 임의 코드 실행은 완전하게 샌드박스화할 수 없습니다.
"""
from __future__ import annotations

import ast
from datetime import datetime
import hashlib
import json
from pathlib import Path
import shutil
import subprocess
import sys
import uuid
import zipfile

import gradio as gr

ROOT = Path(__file__).resolve().parent
LOCAL_RUNS = ROOT / 'local_runs' / 'chatgpt_scripts'
MAX_SCRIPT_BYTES = 1024 * 1024

PROMPT_NOTICE = (
    '⚠️ **보안:** 회사 검사결과서·라벨링데이터의 ChatGPT 업로드가 허용된 경우에만 '
    '원본을 공유하세요. 승인되지 않았다면 비식별 샘플과 스키마/오류 사례만 제공하세요. '
    '경로 문자열만으로 ChatGPT가 사용자 PC의 파일을 열 수는 없습니다. '
    '**이 화면은 ChatGPT API를 호출하지 않습니다.**'
)


def _path(file_value) -> Path | None:
    if not file_value:
        return None
    if isinstance(file_value, dict):
        file_value = file_value.get('path') or file_value.get('name')
    if hasattr(file_value, 'name') and not isinstance(file_value, (str, Path)):
        file_value = file_value.name
    return Path(str(file_value)).expanduser() if file_value else None


def make_prompt(inspection_file, draft_file, labeling_folder, extra_request):
    """입력 파일의 경로만 포함. 절대로 외부 서비스에 자동 전송하지 않음."""
    inspection = _path(inspection_file)
    draft = _path(draft_file)
    folder = (labeling_folder or '').strip()
    def show(path, missing):
        return str(path) if path else missing
    prompt = f'''아래 업무를 Windows 로컬 PC에서 실행할 수 있는 **하나의 완성된 Python 파일(.py)**로 작성해 주세요.
회사 자료를 외부에 공유해도 되는지 확인한 후, 필요한 검사결과서/보완결과서와 허용된 실제 데이터 샘플을 함께 제공하겠습니다.

[업무 목적]
TTA가 작성한 **검사결과서의 오류 목록과 해당 사업의 구문규칙**을 기준으로,
실제 라벨링데이터를 읽어서 '보완 전'에 확인된 오류 상태를 기록하고,
'보완 후'에는 해당 구문규칙과 실제 데이터에 근거한 구체적인 **한국어 수정 제안**을 기록하세요.
기존 보완결과서의 시트명, 규칙 원문, 셀 서식, 행 순서 및 다른 열은 유지하세요.
검사결과서와 실제 파일의 내용이 일치하지 않으면 추정하거나 원본 파일을 수정하지 말고 검토 대상으로 표시하세요.

[입력 경로]
1. 검사결과서 Excel: {show(inspection, '[검사결과서 파일 경로 입력]')}
2. 실제 라벨링데이터 폴더: {folder or '[라벨링데이터 폴더 경로 입력]'}
3. 기존 보완결과서 Excel: {show(draft, '[보완결과서 파일 경로 입력]')}

[핵심 요구사항]
- 검사결과서의 실제 오류 시트명·오류 위치·파일명·규칙 그룹을 동적으로 파악하고 1:1 연결.
- JSON/JSONL/TXT/CSV 등 파일 확장자를 자동 인식. JSON 최상위 $.text와 $.shapes[*].text 같은 계층 경로를 구별.
- 검사 파일명과 보완차수 접미사(예: _1차)를 매칭할 때 오매칭·중복 후보 주의.
- '보완 전': 실제 오류값이 확인되면 값·경로·어떤 구문규칙 위반인지 기재; 확인이 안 되면 그 사유를 표시.
- '보완 후': 실제로 필요한 수정 방향을 구체적인 한국어로 제안; 임의 정답이나 원본 데이터 값을 만들어내지 말 것.
- 구문규칙이 명확히 정답을 규정할 때만 특정 값으로 변경을 제안. 예외·충돌은 근거와 담당자 확인 조건 명시.
- 최종 보완 폴더에서 파일이 없을 때는 오류 파일 부재 사실과 삭제 이력 확인을 구분. 삭제 승인/수정 완료라고 근거 없이 단정하지 말 것.
- 보완 후 **제안 작성 ≠ 실제 보완 완료**. 완료 건수를 임의로 높이지 말 것.
- 원본 검사결과서·보완결과서·라벨링데이터를 삭제하거나 덮어쓰지 않고 결과 Excel을 별도 파일에 저장.
- **사업별 오류값을 if/elif로 하드코딩하지 말고**, 첨부한 문서에서 추출한 규칙·실제값에 기반해 구현.
- 실행에 필요한 패키지, 예외처리, 로그를 포함하고 단독 실행 가능하게 작성.

[DataGuard 통합용 실행 인자: 반드시 이 인터페이스 사용]
python 맞춤검증.py --inspection "검사결과서.xlsx" --data-dir "라벨링데이터_폴더" --draft "보완결과서_초안.xlsx" --output "새_보완결과서.xlsx"
argparse로 위 4개의 필수 인자를 받아, --output 위치에 실제 .xlsx를 저장해야 합니다.

[추가 요청 / 사업별 특이사항]
{(extra_request or '').strip() or '없음. 실제 문서 내용을 확인해 적절한 검사 및 보완 로직을 작성하세요.'}

코드는 일부 발췌가 아니라 **실행 가능한 .py 파일 전체**로 제공해 주세요.
원본 데이터 없이 알 수 없는 처리 방식은 구현된 것처럼 주장하지 말고, 추가 확인이 필요한 부분을 표시해 주세요.'''
    return prompt


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open('rb') as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b''):
            h.update(chunk)
    return h.hexdigest()


def _script_read(uploaded_file):
    p = _path(uploaded_file)
    if not p or not p.is_file():
        raise ValueError('먼저 ChatGPT가 작성한 .py 파일을 첨부하세요.')
    if p.suffix.lower() != '.py':
        raise ValueError('.py 파일만 허용합니다.')
    if p.stat().st_size > MAX_SCRIPT_BYTES:
        raise ValueError('스크립트 최대 크기는 1MB입니다.')
    try:
        source = p.read_text(encoding='utf-8-sig')
    except UnicodeDecodeError:
        raise ValueError('UTF-8 인코딩 .py 파일을 사용하세요.') from None
    tree = ast.parse(source, filename=p.name)
    return p, source, tree


def _risk_flags(tree):
    """단순 정적 확인. 보안 보증이나 완전한 샌드박스가 아닙니다."""
    dangerous = {'exec', 'eval', 'compile', '__import__',
                 'os.system', 'os.popen', 'os.remove', 'os.unlink',
                 'shutil.rmtree', 'shutil.move', 'subprocess.run', 'subprocess.Popen',
                 'subprocess.call', 'subprocess.check_output', 'pathlib.Path.unlink',
                 'socket.socket', 'requests.post', 'requests.put'}
    found = set()
    for node in ast.walk(tree):
        if isinstance(node, ast.Call):
            names = []
            v = node.func
            while isinstance(v, ast.Attribute):
                names.append(v.attr)
                v = v.value
            if isinstance(v, ast.Name):
                names.append(v.id)
            full = '.'.join(reversed(names))
            if full in dangerous or full.endswith('.unlink') or full.endswith('.rmtree'):
                found.add(full)
    return sorted(found)


def preview_script(uploaded_file):
    try:
        path, content, tree = _script_read(uploaded_file)
        digest = sha256_file(path)
        flags = _risk_flags(tree)
        state = {'sha256': digest, 'filename': path.name, 'blocked': bool(flags)}
        status = (f'**첨부 확인:** `{path.name}` · {path.stat().st_size:,} bytes · '
                  f'SHA-256 `{digest[:16]}…` · Python 문법 정상')
        if flags:
            status += '\n\n⛔ **주의: 위험한 실행·삭제 관련 함수 감지. 실행을 차단합니다:** ' + ', '.join(flags)
        else:
            status += ('\n\n✅ 단순 위험 함수 검사에서 발견된 항목 없음. '
                       '**이 검사는 안전성을 보증하지 않습니다.** 전체 코드를 직접 검토하세요.')
        if not all(k in content for k in ('--inspection', '--data-dir', '--draft', '--output')):
            status += ('\n\n⚠️ DataGuard 표준 인자 중 일부가 코드에서 확인되지 않습니다. '
                       'argparse 인터페이스가 맞는지 점검하세요.')
        return status, content[:60000], state
    except (OSError, ValueError, SyntaxError, UnicodeError) as e:
        return f'**파일 확인 실패:** {type(e).__name__}: {e}', '', {}


def save_script(uploaded_file, review_state):
    try:
        path, _, _ = _script_read(uploaded_file)
        digest = sha256_file(path)
        if digest != (review_state or {}).get('sha256'):
            raise ValueError('첨부 파일이 검토 이후 변경됐습니다. 다시 「코드 내용 확인」을 눌러 주세요.')
        LOCAL_RUNS.mkdir(parents=True, exist_ok=True)
        dest = LOCAL_RUNS / ('chatgpt_' + datetime.now().strftime('%Y%m%d_%H%M%S') + '_'
                              + digest[:8] + '.py')
        shutil.copyfile(path, dest)
        return f'**로컬 보관 완료:** `{dest.name}` (GitHub 공유 대상 아님)', str(dest)
    except (OSError, ValueError, SyntaxError) as e:
        return f'**보관 실패:** {e}', None


def run_uploaded_script(uploaded_file, review_state, approved,
                        inspection_file, folder_path, draft_file, timeout_minutes):
    """버튼을 눌러 명시적 승인한 경우에만 로컬 Python을 별도 프로세스로 실행."""
    if not approved:
        return '**실행 중단:** 코드를 직접 검토하고 실행 동의 체크박스를 선택해 주세요.', None, ''
    if not review_state or review_state.get('blocked'):
        return '**실행 중단:** 코드 검토가 필요하거나 위험 함수가 감지됐습니다.', None, ''
    try:
        src, _, tree = _script_read(uploaded_file)
        if sha256_file(src) != review_state.get('sha256'):
            raise ValueError('검토한 파일과 현재 첨부된 파일이 달라졌습니다.')
        flags = _risk_flags(tree)
        if flags:
            raise ValueError('위험 관련 함수가 포함된 스크립트는 실행할 수 없습니다: ' + ', '.join(flags))
        inspection = _path(inspection_file)
        draft = _path(draft_file)
        folder = Path((folder_path or '').strip()).expanduser()
        if not inspection or not inspection.is_file() or inspection.suffix.lower() != '.xlsx':
            raise ValueError('검사결과서 .xlsx 파일을 선택해 주세요.')
        if not draft or not draft.is_file() or draft.suffix.lower() != '.xlsx':
            raise ValueError('보완결과서 초안 .xlsx 파일을 선택해 주세요.')
        if not folder.is_dir():
            raise ValueError('실제 라벨링데이터 폴더를 확인해 주세요.')
        minutes = int(float(timeout_minutes or 10))
        if not 1 <= minutes <= 60:
            raise ValueError('실행 제한 시간은 1~60분 사이여야 합니다.')

        LOCAL_RUNS.mkdir(parents=True, exist_ok=True)
        job = LOCAL_RUNS / (datetime.now().strftime('%Y%m%d_%H%M%S') + '_'
                            + uuid.uuid4().hex[:8])
        job.mkdir()
        script = job / 'submitted_script.py'
        shutil.copyfile(src, script)
        output = job / '보완결과서_검토결과.xlsx'
        inspect_sha, draft_sha = sha256_file(inspection), sha256_file(draft)
        cmd = [sys.executable, str(script), '--inspection', str(inspection),
               '--data-dir', str(folder), '--draft', str(draft), '--output', str(output)]
        process = subprocess.run(cmd, cwd=str(job), shell=False,
                                 capture_output=True, text=True, errors='replace',
                                 timeout=minutes * 60)
        unchanged = (sha256_file(inspection) == inspect_sha and sha256_file(draft) == draft_sha)
        log = ('[STDOUT]\n' + process.stdout[-12000:] + '\n[STDERR]\n' + process.stderr[-12000:]).strip()
        passed = (process.returncode == 0 and output.is_file()
                  and zipfile.is_zipfile(output)
                  and unchanged)
        audit = {'timestamp': datetime.now().isoformat(timespec='seconds'),
                 'script_sha256': review_state['sha256'], 'returncode': process.returncode,
                 'inputs_unchanged': unchanged, 'output_valid_xlsx_zip': bool(output.is_file() and zipfile.is_zipfile(output)),
                 'success': passed}
        (job / 'run_audit.json').write_text(json.dumps(audit, ensure_ascii=False, indent=2), encoding='utf-8')
        if not unchanged:
            return '**경고:** 입력 Excel이 변경됐습니다! 원본 백업과 즉시 비교하세요. 결과를 배포하지 마세요.', None, log
        if process.returncode:
            return f'**실행 실패:** Python 종료 코드 {process.returncode}. 로그를 확인해 주세요.', None, log
        if not output.is_file() or not zipfile.is_zipfile(output):
            return '**실행 실패:** 지정된 위치에 유효한 XLSX 결과가 생성되지 않았습니다.', None, log
        return ('**스크립트 실행 완료:** 새 Excel 파일 생성됨. '
                '**보완 후 내용의 정확성·완료 상태는 검토 후 확정하세요.**'), str(output), log
    except subprocess.TimeoutExpired:
        return '**실행 중단:** 제한 시간을 초과했습니다. 생성된 결과물은 검증 전 사용하지 마세요.', None, ''
    except (OSError, ValueError, SyntaxError) as e:
        return f'**실행 중단:** {type(e).__name__}: {e}', None, ''


# DATAGUARD_CHATGPT_MATERIALS_V02

def collect_materials_for_chatgpt(inspection_file, draft_file, folder_path, per_group, extra_folder_path=None):
    """⑥의 현재 파일/폴더를 복사하여 ChatGPT 전달용 로컬 자료 폴더 구성."""
    try:
        from chatgpt_material_collector import collect_materials
        inspection = _path(inspection_file)
        draft = _path(draft_file)
        folder = Path((folder_path or '').strip().strip('"')).expanduser()
        if not inspection or not inspection.is_file():
            raise ValueError('검사결과서 Excel을 선택해 주세요.')
        if not draft or not draft.is_file():
            raise ValueError('보완결과서 초안 Excel을 선택해 주세요.')
        if not folder.is_dir():
            raise ValueError('라벨링데이터 폴더 경로를 확인해 주세요.')
        output_root = ROOT.parent / 'ChatGPT 보완 후 상태'
        extra = (extra_folder_path or '').strip().strip('\"')
        result = collect_materials(inspection, draft, folder, output_root,
                                   per_group=int(per_group), max_groups=12,
                                   fallback_dir=Path(extra).expanduser() if extra else None)
        note = (f"**자료 수집 완료** · 검사 오류 {result['inspection_errors']:,}행 · "
                f"대표 유형 {result['group_count']}개 · "
                f"실제 라벨링 파일 복사 {result['sample_files']}개 "
                f"(폴더 내 탐색 파일 {result['scanned_files']:,}개)")
        if result.get('fallback_hit'):
            note += f"\n\n**추가 원본 폴더에서 찾아 복사한 오류 파일: {result['fallback_hit']}개** (검사 당시 자료로 구분)"
        note += (f"\n\n**보완결과서 사본 반영:** 전체 오류 파일 {result['checked_error_rows']}건 검사 · "
                 f"최종 폴더 미발견 {result['reconciled_deleted_rows']}건은 "
                 "`보완 후 = 오류가 있는 데이터 삭제`로 기록했습니다. "
                 "원본 Excel은 변경하지 않았으며 삭제 이력은 별도 확인이 필요합니다.")
        if result['sample_files'] == 0:
            note += ('\n\n⚠️ 현재 폴더에서 오류 파일이 발견되지 않았습니다. '
                     '다른 파일을 임의로 채우지 않았습니다. 최종 보완 폴더에서 미발견인 행의 보완 후에는 삭제/제외 처리 문구를 기재했습니다.')
        if result['group_limit_skipped']:
            note += f"\n\n⚠️ 유형 최대 12개 제한으로 {result['group_limit_skipped']:,}개 오류행의 유형이 제외되었습니다."
        note += ('\n\n`4_검증메타데이터/대표오류_파일매칭표.csv`에서 출처를 확인하고 '
                 '**회사/TTA 외부 공유 허용 여부를 확인한 후에만** ChatGPT에 첨부하세요.')
        return note, str(result['folder'])
    except Exception as exc:
        return f'**자료 수집 실패:** {type(exc).__name__}: {exc}', ''


def build_script_help_tab(report_input=None, report_download=None, matcher_folder=None,
                          choose_folder=None):
    """build_app()의 gr.Blocks 문맥 내부에서 호출."""
    gr.Markdown('### ChatGPT에 맞춤 Python 코드 작성 요청 → .py 첨부 → 로컬 실행')
    gr.Markdown('TTA에 공유할 수 있는 절차 안내용입니다. **이 탭은 ChatGPT에 직접 연결되지 않으며**, '
                '복사한 프롬프트를 ChatGPT에서 사용해 받은 Python 파일을 이 화면에 첨부합니다.')
    gr.Markdown(PROMPT_NOTICE)
    with gr.Row():
        use_current = gr.Button('③·④의 현재 입력 가져오기', variant='secondary')
    inspection = gr.File(label='1. TTA 검사결과서 Excel', file_types=['.xlsx'], type='filepath')
    draft = gr.File(label='2. 기존 보완결과서 Excel(③ 초안)', file_types=['.xlsx'], type='filepath')
    with gr.Row():
        folder = gr.Textbox(label='3. 실제 라벨링데이터 폴더 (로컬 경로)', scale=5,
                            placeholder=r'C:\...\2.라벨링데이터_1차')
        browse = gr.Button('📁 폴더 선택...', variant='secondary', scale=1)
    browse_status = gr.Markdown('')
    details = gr.Textbox(label='사업별 특이사항 / ChatGPT에 추가 요청할 내용', lines=3,
                         placeholder='예: 파일명에 _1차 접미사. JSON에서 shapes[*].text와 최상위 text 구분.')
    build_prompt_button = gr.Button('ChatGPT 요청 프롬프트 만들기', variant='primary')
    prompt = gr.Textbox(label='ChatGPT에 복사할 요청문', lines=19,
                        buttons=['copy'], interactive=False)
    gr.Markdown('**주의:** 코드 생성에는 ChatGPT가 실제 파일 내용을 알아야 합니다. '
                '로컬 경로 문자열만으로는 파일을 열 수 없습니다. '
                '회사 정책이 허용하는 자료만 첨부하거나 비식별 샘플을 사용하세요.')
    # DATAGUARD_CHATGPT_MATERIALS_V02
    gr.Markdown('---\n### ChatGPT 전달용 자료 폴더 자동 생성')
    gr.Markdown('위에서 선택한 **검사결과서 Excel + 보완결과서 초안 + 라벨링 폴더**를 그대로 이용합니다. '
                '검사결과서에 오류로 적힌 파일만 찾아 대표 유형별 샘플을 수집합니다. '
                '이미 보완된 파일은 오류가 재현되지 않을 수 있으며, 파일을 찾지 못한 유형은 목록에 기록합니다.')
    # DATAGUARD_CHATGPT_MATERIALS_V03
    gr.Markdown('**선택:** 최종 보완 폴더에서 검사 당시 오류 파일을 찾을 수 없을 때만, 원본 라벨링 폴더를 추가 지정하세요. 출처를 구분하여 복사합니다.')
    with gr.Row():
        material_alt_folder = gr.Textbox(label='검사 당시 원본 라벨링 폴더 (선택사항)', placeholder='원본 폴더를 추가 검색할 때만 선택', scale=5)
        material_alt_browse = gr.Button('📁 원본 폴더 선택...', variant='secondary', scale=1)
    material_alt_status = gr.Markdown('')
    with gr.Row():
        material_count = gr.Dropdown(label='대표 오류 유형별 수집 개수',
                                     choices=[('2개', 2), ('3개', 3)], value=3, scale=1)
        material_button = gr.Button('📁 ChatGPT 전달용 자료 폴더 생성', variant='primary', scale=3)
    material_status = gr.Markdown('')
    material_path = gr.Textbox(label='생성된 자료 폴더 (Windows 파일 탐색기에서 열기)',
                               interactive=False, buttons=['copy'])
    gr.Markdown('**저장 위치:** DataGuard 프로젝트 상위 폴더의 `ChatGPT 보완 후 상태` 하위. '
                '검사결과서·보완결과서·대표 실제 라벨링 파일·오류 매칭표·요청 프롬프트가 들어 있습니다. '
                '**외부 ChatGPT에 자동 전송하지 않습니다.**')

    gr.Markdown('---\n### ChatGPT가 작성한 .py 첨부 및 검토')
    uploaded = gr.File(label='ChatGPT에서 받은 Python 파일 (.py)', file_types=['.py'], type='filepath')
    review = gr.Button('코드 내용 확인', variant='secondary')
    status = gr.Markdown('')
    code = gr.Code(label='첨부한 Python 코드 미리보기 (실행 전 직접 검토)',
                   language='python', interactive=False, lines=19)
    reviewed = gr.State({})
    save = gr.Button('확인한 .py 로컬 보관', variant='secondary')
    save_status = gr.Markdown('')
    saved_file = gr.File(label='보관된 .py 다운로드', interactive=False)
    gr.Markdown('---\n### 선택: 첨부한 Python을 현재 PC에서 실행')
    gr.Markdown('⚠️ **보안 위험:** ChatGPT가 작성한 코드는 실수나 위험한 파일 작업을 포함할 수 있습니다. '
                'Python 코드는 완전한 샌드박스로 격리되지 않습니다. '
                '회사 승인 및 백업을 완료하고, 코드 전체를 직접 검토한 뒤 실행하세요. '
                '**첨부·미리보기·보관 단계에서는 코드가 실행되지 않습니다.**')
    approved = gr.Checkbox(label='코드 전체를 확인했고, 회사 데이터 처리 및 이 PC에서의 실행을 승인합니다.', value=False)
    timeout = gr.Number(label='실행 제한 시간(분)', value=10, minimum=1, maximum=60, precision=0)
    run = gr.Button('검토 완료한 .py 실행 (원본 백업 필수)', variant='secondary')
    result = gr.Markdown('')
    output = gr.File(label='새로 생성된 보완결과서 Excel', interactive=False)
    logs = gr.Textbox(label='Python 실행 로그 (마지막 12,000자)', lines=9, interactive=False)

    if report_input is not None and report_download is not None and matcher_folder is not None:
        use_current.click(
            lambda a,b,c: (gr.update(value=a),gr.update(value=b),c or ''),
            inputs=[report_input, report_download, matcher_folder],
            outputs=[inspection, draft, folder])
    else:
        use_current.click(lambda: ('','',''), outputs=[inspection, draft, folder])
    if choose_folder is not None:
        browse.click(choose_folder, inputs=[folder], outputs=[folder, browse_status], concurrency_limit=1)
    build_prompt_button.click(make_prompt, [inspection, draft, folder, details], [prompt])
    if choose_folder is not None:
        material_alt_browse.click(choose_folder, inputs=[material_alt_folder],
                                 outputs=[material_alt_folder, material_alt_status], concurrency_limit=1)
    material_button.click(
        collect_materials_for_chatgpt,
        inputs=[inspection, draft, folder, material_count, material_alt_folder],
        outputs=[material_status, material_path], concurrency_limit=1)

    review.click(preview_script, [uploaded], [status, code, reviewed])
    uploaded.change(lambda: ('', '', {}, False), outputs=[status, code, reviewed, approved])
    save.click(save_script, [uploaded, reviewed], [save_status, saved_file])
    run.click(run_uploaded_script,
              [uploaded, reviewed, approved, inspection, folder, draft, timeout],
              [result, output, logs], concurrency_limit=1)
