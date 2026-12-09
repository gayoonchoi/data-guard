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
import os
import time
import re
from pathlib import Path
import shutil
import subprocess
import sys
import uuid
import zipfile

import gradio as gr
from csv_row_mapping import MODES, resolve_mode, prompt_policy
from dataguard_stage4_core import is_plugin, plugin_contract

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


PROMPT_TEMPLATE = """[DataGuard | ④ 특화 검증 플러그인 작성 요청 — 계약 v1]

첨부한 검사결과서, 보완결과서 초안, 구문규칙, 대표 오류 샘플 및 매칭표를 분석해 사업별 특화 검증 함수만 작성해 주세요.
DataGuard 공통 엔진은 Excel 읽기/대조, 파일 탐색 및 매칭, 실제 데이터 읽기, 결과 문구, Excel·CSV·JSON 출력, 실행 승인을 이미 담당합니다.
전체 CLI 스크립트, Excel 편집, 파일 I/O, 파일 삭제/변경, 네트워크, 외부 API, main() 및 argparse를 구현하지 마세요.

[필수 Python 계약]
DATAGUARD_PLUGIN_VERSION = 1
PROJECT_ID = "사업번호 3자리"
MAPPING_MODE = "direct"  # 또는 "csv_row"; 아래 실제 설정과 일치
def propose(entry, rules, data):
    # 실제 런타임 값과 검사 규칙을 대조
    return {"action": "hold", "detail": "판정 근거", "current": "현재 확인값"}

- entry: dict. sheet(검사 시트), row(검사 Excel 행), group(정수), kind(파일/구조/형식), name, folder, error, prop, rule, msg.
- rules: 해당 그룹 검사 구문규칙 시트의 전체 행 tuple[tuple, ...]. 원본 행·열 순서 그대로이며 헤더도 포함합니다.
- data: 실제 매칭된 데이터. 공통 엔진이 읽어서 넘깁니다. relative_path는 데이터 폴더 기준 상대경로.
  direct: kind="json", payload=파싱된 JSON 객체. 현재 지원 범위는 개별 JSON 파일입니다.
  csv_row: kind="csv", header=컬럼명 tuple, rows=전체 레코드 tuple, row=현재 참조행 tuple, row_number=헤더 제외 1부터 시작, encoding=인코딩.
- 반환 dict 허용 키: action, detail, current, old, new. detail/current는 간결한 근거/현재 확인값.
- action="hold": 불명확·미지원·원본 요소 부족. 임의 값 생성 금지.
- action="existing": 해당 오류가 실제로 재현되지 않음을 규칙으로 확인. detail에 검증 근거를 기록. 최종 완료 확정 아님.
- action="value": 명확한 변경 후보. old/new는 문자열, detail에 실제값과 허용 규칙 근거.
- action="rename_column": CSV 컬럼명 변경 후보, old/new는 실제 컬럼명/정확한 목표 컬럼명 문자열.
- action="remove_column": CSV 컬럼 제거 후보, old는 실제 컬럼명 문자열. 제거 근거가 명확한 경우에만 사용.
- 해당 오류를 판단할 수 없으면 반드시 hold. 실제 파일이 없거나 동명 후보가 있으면 공통 엔진이 보류하므로 처리할 필요 없음.
- 모든 반환은 수정 제안이며, 수정/삭제/완료 처리는 금지. 보완 후 문구는 엔진이 생성.
- 최상위는 리터럴 상수, import, 함수 정의만 허용. 데코레이터/기본 인자/global/nonlocal/dunder/동적 실행 금지.
- import 허용: re, json, math, decimal, collections, itertools, functools, statistics, unicodedata, typing, __future__. 파일 I/O 및 외부 모듈 금지.
- 파일별 값이나 검사 오류 수를 하드코딩하지 마세요. 샘플은 구조 이해용일 뿐 실제 전체 데이터는 로컬에서 전달됩니다.
- CSV는 행 위치 변경 가능성에 유의하고, 범위 오류 해소를 주장하려면 해당 컬럼 전체의 규칙 충족을 확인하세요. 임의 상한/하한 치환 금지.
- 007/013/017 결과는 기존 DataGuard 표준 출력 정책으로 추가 검증됩니다. 그 외 사업도 ⑤·⑥ 재검증 전에는 완료로 간주하지 않습니다.

결과물: 위 계약을 구현한 UTF-8 .py 파일 하나. 설명보다 실행 가능한 특화 코드에 집중하세요.
"""


def recommended_script_name(inspection_file, draft_file, labeling_folder):
    def stem(value):
        return Path(str(value or '').replace('\\', '/')).stem
    inspection, draft = stem(inspection_file), stem(draft_file)
    number = re.search(r'\((\d{3})\)', inspection + ' ' + draft)
    name = re.sub(r'^\s*\(\d{3}\)\s*', '', inspection)
    name = re.sub(r'^.*?검사결과서[ _-]*', '', name)
    name = re.sub(r'[ _-]+(?:\d{6,8}|v\d.*|\d+차)(?:[ _().-].*)?$', '', name)
    name = re.sub(r'[<>:"/\\|?*]', '_', name).strip(' _[]')
    if not number or not name or name == inspection:
        name = '사업명_확인필요'
    rounds = re.search(r'(\d+차)', draft) or re.search(r'(\d+차)', str(labeling_folder or ''))
    return f"({number.group(1) if number else '사업번호'})오류검증보완_{name}_{rounds.group(1) if rounds else '보완차수'}_{datetime.now():%y%m%d}.py"


def make_prompt(inspection_file, draft_file, labeling_folder, extra_request, mapping_mode="auto"):
    inspection = _path(inspection_file)
    draft = _path(draft_file)
    filename = recommended_script_name(inspection, draft, labeling_folder)
    mode = resolve_mode(inspection, mapping_mode)
    project = re.search(r'\((\d{3})\)', filename)
    result = PROMPT_TEMPLATE + "\n\n" + prompt_policy(inspection, mapping_mode) + f"""
[현재 사업 설정 — 필수]
- PROJECT_ID = "{project.group(1) if project else '[사업번호 확인 필요]'}"
- MAPPING_MODE = "{mode}"
- 권장 Python 파일명: {filename}
- 검사결과서 파일명: {inspection.name if inspection else '[미선택]'}
- 보완결과서 파일명: {draft.name if draft else '[미선택]'}
"""
    if (extra_request or '').strip():
        result += '\n\n[사업별 추가 요청 — 계약과 충돌하지 않는 범위]\n' + extra_request.strip()
    return result


def export_prompt(inspection_file, draft_file, labeling_folder, extra_request, mapping_mode="auto"):
    """Always regenerate from current inputs; no stale text or external API."""
    prompt = make_prompt(inspection_file, draft_file, labeling_folder, extra_request, mapping_mode)
    destination = LOCAL_RUNS / 'prompts' / uuid.uuid4().hex
    destination.mkdir(parents=True, exist_ok=True)
    target = destination / Path(recommended_script_name(_path(inspection_file), _path(draft_file), labeling_folder)).with_suffix('.txt').name
    target.write_text(prompt, encoding='utf-8-sig')
    return prompt, str(target)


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


def _excel_performance_notes(tree):
    """성능 관련 참고 안내만 생성. 정적 추측으로 실행을 차단하지 않음.

    함수/메서드 단위로 확인하며 서로 다른 함수의 Excel 읽기/쓰기를
    혼동하지 않습니다. AST 분석은 실행시간을 보증하지 않습니다.
    """
    notes = []
    scopes = [n for n in ast.walk(tree)
              if isinstance(n, (ast.FunctionDef, ast.AsyncFunctionDef))]
    if not scopes:
        scopes = [tree]
    for scope in scopes:
        # 중첩 함수는 별도 스코프로 취급
        nodes = [n for n in ast.walk(scope)
                 if n is scope or not isinstance(n, (ast.FunctionDef, ast.AsyncFunctionDef))]
        readonly = any(
            isinstance(n, ast.keyword) and n.arg == 'read_only'
            and isinstance(n.value, ast.Constant) and n.value.value is True
            for n in nodes)
        cell_access = any(
            isinstance(n, ast.Call) and isinstance(n.func, ast.Attribute)
            and n.func.attr == 'cell' for n in nodes)
        repeated = any(isinstance(n, (ast.For, ast.While)) for n in nodes)
        if readonly and cell_access and repeated:
            name = getattr(scope, 'name', '최상위 코드')
            notes.append(f'`{name}()` 내부에 읽기 전용 Excel 셀 반복 조회 가능성이 있습니다. '
                         '실제 성능은 코드를 확인하세요.')
    return notes


def preview_script(uploaded_file):
    try:
        path, content, tree = _script_read(uploaded_file)
        digest = sha256_file(path)
        flags = _risk_flags(tree)
        plugin = is_plugin(tree)
        if plugin:
            try:
                plugin_contract(tree)
            except ValueError as exc:
                flags.append('플러그인 계약 위반: '+str(exc))
        state = {'sha256': digest, 'filename': path.name,
                 'blocked': bool(flags), 'risk_flags': flags, 'plugin': plugin}
        status = (f'**파일 검토 완료:** `{path.name}` · '
                  f'{path.stat().st_size:,} bytes · '
                  f'SHA-256 `{digest[:16]}…` · Python 문법 정상')
        if flags:
            status += ('\n\n**실행 차단 — 위험 함수 발견:** ' + ', '.join(flags)
                       + '\n코드를 검토하고 안전한 방식으로 수정한 뒤 다시 업로드하세요.')
        else:
            status += ('\n\n**1차 보안 검사:** 차단 대상 함수가 발견되지 않았습니다. '
                       '단, 정적 검사는 코드 안전성을 보증하지 않으므로 직접 검토가 필요합니다.')
        notes = _excel_performance_notes(tree)
        if notes:
            status += ('\n\n**Excel 성능 참고(실행 차단 아님):** '
                       + ' / '.join(notes))
        if plugin:
            status += '\n\n**실행 방식:** 특화 검증 플러그인 v1 · DataGuard 공통 엔진'
        else:
            status += '\n\n**실행 방식:** 기존 독립 Python 코드 (호환 모드)'
        if not plugin and not all(k in content for k in
                   ('--inspection', '--data-dir', '--draft', '--output')):
            status += ('\n\n**표준 인자 확인 필요:** '
                       '`--inspection`, `--data-dir`, `--draft`, `--output` 중 '
                       '일부가 코드에서 확인되지 않습니다.')
        if not flags:
            status += ('\n\n**다음 작업:** 코드 미리보기 확인 → '
                       '실행 동의 체크 → 로컬 실행. '
                       '실제 데이터 수정 여부는 실행 결과와 파일을 따로 검증하세요.')
        return status, content[:60000], state
    except (OSError, ValueError, SyntaxError, UnicodeError) as e:
        return (f'**파일 확인 실패:** {type(e).__name__}: {e}', '', {})


def _friendly_run_summary(stdout):
    """검증 로그에서 확인된 사실만 사용자 안내로 표시한다."""
    import ast as _ast
    info = []
    match = re.search(r'오류행\s*[:：]\s*([\d,]+)', stdout)
    if match:
        info.append(f'분석한 오류행: **{match.group(1)}건**')
    state_match = re.search(r'상태\s*[:：]\s*(\{[^\r\n]*\})', stdout)
    if state_match:
        try:
            counts = _ast.literal_eval(state_match.group(1))
            if isinstance(counts, dict):
                for k, v in counts.items():
                    if isinstance(v, int) and not isinstance(v, bool) and len(info) < 9:
                        info.append(f'{k}: **{v:,}건**')
        except (ValueError, SyntaxError, TypeError, MemoryError):
            pass
    return ('\n\n**검증 결과**\n' + '  \n'.join(info)) if info else ''


def desktop_folder():
    """Resolve redirected Windows Desktop (including OneDrive) where possible."""
    if sys.platform == 'win32':
        import ctypes
        from ctypes import wintypes
        class GUID(ctypes.Structure):
            _fields_ = [('Data1', ctypes.c_uint32), ('Data2', ctypes.c_uint16),
                        ('Data3', ctypes.c_uint16), ('Data4', ctypes.c_ubyte * 8)]
        guid = GUID.from_buffer_copy(uuid.UUID('B4BFCC3A-DB2C-424C-B029-7FE99A87C641').bytes_le)
        pointer = ctypes.c_void_p()
        get_path = ctypes.windll.shell32.SHGetKnownFolderPath
        get_path.argtypes = [ctypes.POINTER(GUID), wintypes.DWORD, wintypes.HANDLE, ctypes.POINTER(ctypes.c_void_p)]
        get_path.restype = ctypes.c_long
        try:
            if get_path(ctypes.byref(guid), 0, None, ctypes.byref(pointer)) == 0 and pointer.value:
                return Path(ctypes.wstring_at(pointer))
        finally:
            if pointer.value:
                free = ctypes.windll.ole32.CoTaskMemFree
                free.argtypes = [ctypes.c_void_p]
                free.restype = None
                free(pointer)
        raise OSError('Windows 바탕화면 경로를 확인하지 못했습니다.')
    return Path.home() / 'Desktop'


def _open_desktop_archive_folder(folder_name):
    """Open only fixed DataGuard archive folders, not arbitrary user paths."""
    if folder_name not in ('파이썬 코드', '보완결과서 집합'):
        return '지원하지 않는 보관 폴더입니다.'
    try:
        path = desktop_folder() / folder_name
        if not path.is_dir():
            return f'보관 폴더가 아직 없습니다. 먼저 파일을 보관해 주세요: `{path}`'
        if sys.platform != 'win32':
            return f'파일 탐색기에서 다음 경로를 직접 여세요: `{path}`'
        os.startfile(str(path))
        return f'파일 탐색기에서 보관 폴더를 열었습니다: `{path}`'
    except (OSError, ValueError, RuntimeError) as exc:
        return f'보관 폴더 열기 실패: {exc}. 표시된 저장 경로를 확인해 주세요.'


def open_saved_script_folder():
    return _open_desktop_archive_folder('파이썬 코드')


def open_archived_report_folder():
    return _open_desktop_archive_folder('보완결과서 집합')


def _safe_script_filename(value):
    name = str(value or '').strip()
    if not name or re.search(r'[<>:"/\\|?*\x00-\x1f]', name) or name.endswith(('.', ' ')):
        raise ValueError('파일명만 입력하세요. 경로 또는 Windows 금지 문자는 사용할 수 없습니다.')
    if not name.lower().endswith('.py'):
        name += '.py'
    if re.match(r'^(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(?:\.|$)', name, re.I):
        raise ValueError('Windows 예약 파일명은 사용할 수 없습니다.')
    return name


def save_script(uploaded_file, review_state, save_name=None):
    try:
        path, _, tree = _script_read(uploaded_file)
        digest = sha256_file(path)
        if digest != (review_state or {}).get('sha256'):
            raise ValueError('첨부 파일이 검토 이후 변경됐습니다. 다시 「코드 내용 확인」을 눌러 주세요.')
        if review_state.get('blocked') or _risk_flags(tree):
            raise ValueError('위험 함수가 감지된 코드는 보관할 수 없습니다. 코드를 수정한 뒤 다시 검토하세요.')
        content = path.read_bytes()
        if hashlib.sha256(content).hexdigest() != digest:
            raise ValueError('파일이 변경됐습니다. 다시 검토해 주세요.')
        filename = _safe_script_filename(save_name or path.name)
        directory = desktop_folder() / '파이썬 코드'
        directory.mkdir(parents=True, exist_ok=True)
        dest = directory / filename
        # Never overwrite a different reviewed script. Reuse identical content.
        for i in range(1, 10001):
            dest = directory / (filename if i == 1 else f'{Path(filename).stem} ({i}).py')
            try:
                with dest.open('xb') as f:
                    f.write(content)
                break
            except FileExistsError:
                if dest.is_file() and sha256_file(dest) == digest:
                    break
        else:
            raise ValueError('동일한 파일명이 너무 많습니다. 다른 이름을 입력하세요.')
        # Gradio restricts serving files outside the app/temp folder. Expose only
        # this reviewed file, never grant access to the entire Desktop.
        import tempfile
        download_dir = Path(tempfile.mkdtemp(prefix='dataguard_reviewed_'))
        download = download_dir / dest.name
        download.write_bytes(content)
        return f'**로컬 보관 완료:** `{dest}` (GitHub 공유 대상 아님)', str(download)
    except (OSError, ValueError, SyntaxError) as e:
        return f'**보관 실패:** {e}', None


def archive_completed_report(output, *, final=False, draft=False):
    """Archive stage-3 drafts, stage-4 reports or stage-6 finals without overwriting."""
    if final and draft:
        raise ValueError("초안과 최종 결과서 보관 옵션을 동시에 사용할 수 없습니다.")
    output = Path(output)
    if not output.is_file() or output.suffix.lower() != '.xlsx':
        raise ValueError('보관할 보완결과서 Excel 파일이 없습니다.')
    directory = desktop_folder() / '보완결과서 집합'
    if final:
        directory = directory / '보완_1차_결과서'
    elif draft:
        directory = directory / '보완결과서 초안'
    directory.mkdir(parents=True, exist_ok=True)
    size = output.stat().st_size
    digest = sha256_file(output)
    for i in range(1, 10001):
        dest = directory / (output.name if i == 1 else f'{output.stem} ({i}).xlsx')
        try:
            target = dest.open('xb')
        except FileExistsError:
            if dest.is_file() and dest.stat().st_size == size and sha256_file(dest) == digest:
                return dest
            continue
        try:
            with target, output.open('rb') as source:
                shutil.copyfileobj(source, target, length=1024 * 1024)
            if sha256_file(dest) != digest:
                raise OSError('보관 사본의 무결성 검사에 실패했습니다.')
        except BaseException:
            # Remove only the newly created, incomplete copy.
            dest.unlink(missing_ok=True)
            raise
        return dest
    raise OSError('동일한 보완결과서 파일명이 너무 많습니다.')


def _read_log_tail(path, limit=12000):
    with path.open('rb') as f:
        f.seek(max(0, path.stat().st_size - limit * 4))
        return f.read(limit * 4).decode('utf-8', errors='replace')[-limit:]


def _live_logs(stdout_path, stderr_path):
    stdout, stderr = _read_log_tail(stdout_path), _read_log_tail(stderr_path)
    return stdout, ('[STDOUT]\n' + stdout + '\n[STDERR]\n' + stderr).strip()


def _run_with_live_logs(cmd, job, minutes, progress):
    """Poll a single approved process; stream bounded log tails without pipe deadlocks."""
    stdout_path, stderr_path = job / 'stdout.log', job / 'stderr.log'
    env = dict(os.environ, PYTHONIOENCODING='utf-8', PYTHONUNBUFFERED='1')
    with stdout_path.open('wb') as out, stderr_path.open('wb') as err:
        process = subprocess.Popen(cmd, cwd=str(job), shell=False, stdout=out, stderr=err, env=env)
        deadline = time.monotonic() + minutes * 60
        try:
            while process.poll() is None:
                stdout, log = _live_logs(stdout_path, stderr_path)
                last = next((line.strip() for line in reversed(stdout.splitlines()) if line.strip()), '')
                sub = re.fullmatch(r'CSV\s+(\d+)/(\d+):.*', last)
                ratio = (int(sub[1]), int(sub[2])) if sub and 0 < int(sub[1]) <= int(sub[2]) else None
                progress(2, last[:350] or 'Python 실행 중 · 작업 로그 대기', log, ratio)
                remaining = deadline - time.monotonic()
                if remaining <= 0:
                    process.kill()
                    process.wait()
                    stdout, log = _live_logs(stdout_path, stderr_path)
                    return None, stdout, log
                try:
                    process.wait(timeout=min(1, remaining))
                except subprocess.TimeoutExpired:
                    pass
        finally:
            if process.poll() is None:
                process.kill()
                process.wait()
    stdout, log = _live_logs(stdout_path, stderr_path)
    return process.returncode, stdout, log


def _require_run_excel(file_value, label):
    path = _path(file_value)
    if path is None:
        raise ValueError(f'{label}가 첨부되지 않았습니다. ④ 상단에서 현재 결과 불러오기 또는 원본 .xlsx를 직접 첨부한 뒤 다시 실행해 주세요.')
    if path.suffix.lower() != '.xlsx':
        raise ValueError(f'{label}는 .xlsx 파일이어야 합니다: {path.name}')
    if not path.is_file():
        raise ValueError(f'{label} 파일 경로가 유효하지 않습니다: {path.name}. 프로그램 재시작 또는 임시 파일 만료일 수 있습니다. ④ 상단에서 해당 원본 Excel을 다시 첨부해 주세요.')
    return path


def run_uploaded_script(uploaded_file, review_state, approved,
                        inspection_file, folder_path, draft_file, timeout_minutes, progress=None):
    """버튼을 눌러 명시적 승인한 경우에만 로컬 Python을 별도 프로세스로 실행."""
    progress = progress or (lambda *args: None)
    if not approved:
        return '**실행 중단:** 코드를 직접 검토하고 실행 동의 체크박스를 선택해 주세요.', None, ''
    if not review_state or review_state.get('blocked'):
        return ('**실행 중단:** 먼저 「코드 내용 확인」을 누르고 결과를 확인하세요. ' '위험 함수가 감지된 경우 해당 코드를 수정한 뒤 다시 첨부해야 합니다.'), None, ''
    try:
        src, _, tree = _script_read(uploaded_file)
        if sha256_file(src) != review_state.get('sha256'):
            raise ValueError('검토한 파일과 현재 첨부된 파일이 달라졌습니다.')
        flags = _risk_flags(tree)
        if flags:
            raise ValueError('위험 관련 함수가 포함된 스크립트는 실행할 수 없습니다: ' + ', '.join(flags))
        plugin = is_plugin(tree)
        if plugin:
            plugin_mode, plugin_project = plugin_contract(tree)
        inspection = _require_run_excel(inspection_file, '검사결과서')
        draft = _require_run_excel(draft_file, '보완결과서 초안')
        inspection_id = re.search(r'\((\d{3})\)', inspection.name)
        draft_id = re.search(r'\((\d{3})\)', draft.name)
        if plugin and (not inspection_id or inspection_id.group(1) != plugin_project):
            raise ValueError('특화 플러그인의 PROJECT_ID와 검사결과서 사업번호가 일치해야 합니다.')
        if inspection_id and draft_id and inspection_id.group(1) != draft_id.group(1):
            raise ValueError('검사결과서와 보완결과서의 사업번호가 다릅니다. ④ 상단에서 동일 사업 파일을 선택해 주세요.')
        folder_text = (folder_path or '').strip()
        if not folder_text:
            raise ValueError('실제 라벨링데이터 폴더가 선택되지 않았습니다. ④ 상단에서 폴더를 선택해 주세요.')
        folder = Path(folder_text).expanduser()
        if not folder.is_dir():
            raise ValueError('실제 라벨링데이터 폴더를 확인해 주세요.')
        minutes = int(float(timeout_minutes or 10))
        if not 1 <= minutes <= 60:
            raise ValueError('실행 제한 시간은 1~60분 사이여야 합니다.')

        progress(1, '코드 검토 및 입력 경로 확인 완료 · 실행 준비 중', '', None)
        LOCAL_RUNS.mkdir(parents=True, exist_ok=True)
        job = LOCAL_RUNS / (datetime.now().strftime('%Y%m%d_%H%M%S') + '_'
                            + uuid.uuid4().hex[:8])
        job.mkdir()
        script = job / 'submitted_script.py'
        shutil.copyfile(src, script)
        if sha256_file(script) != review_state['sha256']:
            raise ValueError('실행 사본이 검토 파일과 다릅니다.')
        report_name = recommended_script_name(
            inspection,
            draft,
            folder
        ).replace(
            '오류검증보완_',
            '구문정확성_보완결과서_',
            1
        )

        output = job / Path(report_name).with_suffix('.xlsx').name
        inspect_sha, draft_sha = sha256_file(inspection), sha256_file(draft)
        cmd = ([sys.executable, str(ROOT / 'dataguard_stage4_core.py'), '--plugin', str(script)]
               if plugin else [sys.executable, str(script)])
        cmd += ['--inspection', str(inspection), '--data-dir', str(folder), '--draft', str(draft), '--output', str(output)]
        progress(2, '실행 준비 완료 · Python 실행 중', '', None)
        returncode, stdout, log = _run_with_live_logs(cmd, job, minutes, progress)
        if returncode == 0:
            progress(3, 'Python 정상 종료 · 입력 Excel 및 결과 파일 검사 중', log, None)
        unchanged = (sha256_file(inspection) == inspect_sha and sha256_file(draft) == draft_sha)
        valid_xlsx = False
        if output.is_file() and zipfile.is_zipfile(output):
            with zipfile.ZipFile(output) as z:
                valid_xlsx = {'[Content_Types].xml', 'xl/workbook.xml'}.issubset(z.namelist()) and z.testzip() is None
        passed = returncode == 0 and valid_xlsx and unchanged
        audit = {'timestamp': datetime.now().isoformat(timespec='seconds'),
                 'script_sha256': review_state['sha256'], 'returncode': returncode,
                 'execution_mode': 'plugin_v1' if plugin else 'legacy',
                 'inputs_unchanged': unchanged, 'output_valid_xlsx_zip': valid_xlsx,
                 'success': passed}
        (job / 'run_audit.json').write_text(json.dumps(audit, ensure_ascii=False, indent=2), encoding='utf-8')
        if not unchanged:
            return '**경고:** 입력 Excel이 변경됐습니다! 원본 백업과 즉시 비교하세요. 결과를 배포하지 마세요.', None, log
        if returncode is None:
            return '**실행 중단:** 제한 시간을 초과했습니다. 생성된 결과물은 검증 전 사용하지 마세요.', None, log
        if returncode:
            return f'**실행 실패:** Python 종료 코드 {returncode}. 로그를 확인해 주세요.', None, log
        if not valid_xlsx:
            return '**실행 실패:** 지정된 위치에 유효한 XLSX 결과가 생성되지 않았습니다.', None, log
        policy_notice = ''
        if inspection_id and inspection_id.group(1) in ('007', '013', '017'):
            from dataguard_stage4_policy import normalize_report
            normalized = job / '표준화_검토본.xlsx'
            mode = 'csv_row' if inspection_id.group(1) == '007' else 'direct'
            try:
                progress(3, 'DataGuard 표준 출력 정책 적용 · 원본 규칙 및 실제 데이터 대조 중', log, None)
                policy_result = normalize_report(draft, output, normalized, folder, mode,
                    progress=lambda stage, text: progress(3, '표준 출력 정책 · '+text, log, None))
                if sha256_file(inspection)!=inspect_sha or sha256_file(draft)!=draft_sha:
                    raise ValueError('표준화 중 원본 Excel 변경')
                raw = job / ('LLM원본_' + output.name)
                output.rename(raw)
                normalized.rename(output)
                audit['output_policy'] = policy_result
                audit['raw_llm_report'] = str(raw)
                policy_notice = ('\n\n**DataGuard 표준 출력 정책 v'+policy_result['policy']+' 적용:** '
                    f"{policy_result['count']:,}행 · " + ' / '.join(f'{k} {v:,}건' for k,v in policy_result['counts'].items())
                    + ' · 최종 보완 완료는 ⑤·⑥에서만 확정합니다.')
                log += '\n[DataGuard 표준 출력 정책] ' + json.dumps(policy_result, ensure_ascii=False)
            except Exception as exc:
                audit['success']=False
                audit['output_policy_error']=str(exc)
                (job / 'run_audit.json').write_text(json.dumps(audit, ensure_ascii=False, indent=2), encoding='utf-8')
                return f'**실행 중단:** 표준 출력 정책 적용 실패: {type(exc).__name__}: {exc} (원래 Python 결과는 실행 폴더에 보존됨)', None, log
        progress(4, '결과 XLSX 무결성 확인 완료 · 바탕화면 자동 보관 및 결과 연결 중', log, None)
        try:
            archived = archive_completed_report(output)
            audit['desktop_archive'] = str(archived)
            audit['desktop_archive_success'] = True
            archive_notice = f'\n\n**바탕화면 자동 보관 완료:** `{archived}`'
        except (OSError, ValueError) as exc:
            audit['desktop_archive_success'] = False
            audit['desktop_archive_error'] = str(exc)
            archive_notice = (f'\n\n**바탕화면 자동 보관 실패:** {exc}\n\n'
                              '생성된 Excel은 아래에서 다운로드할 수 있으며 ⑤ 단계 연결은 유지됩니다.')
        try:
            (job / 'run_audit.json').write_text(json.dumps(audit, ensure_ascii=False, indent=2), encoding='utf-8')
        except OSError as exc:
            log += f'\n[보관 감사 로그 갱신 실패] {exc}'
        # Keep the original job result for Gradio and stage ⑤. Only a verified
        # copy is archived; no Desktop-wide serving permission is needed.
        return ('**보완결과서 Excel 생성 완료**\n\n'
                'Python이 정상 종료했고 새 결과 Excel이 생성되었습니다.'
                + (policy_notice or _friendly_run_summary(stdout)) + archive_notice
                + '\n\n**현재 상태:** 보고서 파일이 생성된 것이며, '
                  '실제 라벨링 데이터 수정 완료를 뜻하지 않습니다. '
                  '결과 Excel의 보완 전·후 내용과 실제 파일을 확인하세요.\n\n'
                  '**다음 단계:** ⑤ 실제 데이터 연결 및 수정 → '
                  '⑥ 보완 전후 Excel 최종 반영. '
                  '상세 정보는 아래 실행 로그에서 확인할 수 있습니다.'), str(output), log
    except subprocess.TimeoutExpired:
        return '**실행 중단:** 제한 시간을 초과했습니다. 생성된 결과물은 검증 전 사용하지 마세요.', None, ''
    except (OSError, ValueError, SyntaxError) as e:
        return f'**실행 중단:** {type(e).__name__}: {e}', None, ''


def _execution_progress_html(done, message, elapsed, failed=False, ratio=None):
    html = _material_progress_html(done, message, elapsed, failed)
    if ratio:
        current, total = ratio
        pct = current * 100 // total
        extra = f'<div style="margin-top:12px;font-weight:600;">CSV 대조 완료 {current}/{total}개 ({pct}%)</div><div role="progressbar" aria-label="CSV 파일 대조" aria-valuenow="{pct}" aria-valuemin="0" aria-valuemax="100" style="height:16px;background:#e2e8f0;border:1px solid #64748b;border-radius:5px;overflow:hidden;"><div style="width:{pct}%;height:100%;background:#2563eb;"></div></div>'
        html = html.rsplit('</div>', 1)[0] + extra + '</div>'
    return html


def stream_uploaded_script(*args):
    import queue
    import threading
    events = queue.Queue()
    started = time.monotonic()
    done, message, logs, ratio = 0, '검토 상태 및 실행 승인 확인 중', '', None
    def publish(stage, text, log, sub):
        events.put(('progress', (stage, text, log, sub)))
    def worker():
        try:
            result = run_uploaded_script(*args, progress=publish)
        except Exception as exc:
            result = (f'**실행 중단:** {type(exc).__name__}: {exc}', None, '')
        events.put(('result', result))
    yield _execution_progress_html(done, message, 0), '', None, '', None
    threading.Thread(target=worker, daemon=True).start()
    while True:
        try:
            kind, data = events.get(timeout=1)
        except queue.Empty:
            yield _execution_progress_html(done, message, time.monotonic()-started, ratio=ratio), gr.skip(), gr.skip(), gr.skip(), gr.skip()
            continue
        if kind == 'result':
            status, path, final_log = data
            yield (_execution_progress_html(5 if path else done,
                     '보완결과서 Excel 생성 완료' if path else '실행 실패 또는 중단 · 아래 상태 및 로그 확인',
                     time.monotonic()-started, failed=not path), status, path, final_log or logs, path or None)
            return
        done, message, logs, ratio = data
        yield _execution_progress_html(done, message, time.monotonic()-started, ratio=ratio), gr.skip(), gr.skip(), logs, gr.skip()


def stream_uploaded_script_no_forward(*args):
    for update in stream_uploaded_script(*args):
        yield update[:4]


# DATAGUARD_CHATGPT_MATERIALS_V02

def collect_materials_for_chatgpt(inspection_file, draft_file, folder_path, per_group, extra_folder_path=None, extra_request=None, mapping_mode="auto", progress=None):
    """⑥의 현재 파일/폴더를 복사하여 ChatGPT 전달용 로컬 자료 폴더 구성."""
    try:
        from chatgpt_material_collector import collect_materials
        inspection = _path(inspection_file)
        draft = _path(draft_file)
        folder_text = (folder_path or '').strip().strip('"')
        folder = Path(folder_text).expanduser()
        if not inspection or not inspection.is_file():
            raise ValueError('검사결과서 Excel을 선택해 주세요.')
        if not draft or not draft.is_file():
            raise ValueError('보완결과서 초안 Excel을 선택해 주세요.')
        if not folder_text or not folder.is_dir():
            raise ValueError('라벨링데이터 폴더 경로를 확인해 주세요.')
        output_root = ROOT.parent / 'ChatGPT 보완 후 상태'
        extra = (extra_folder_path or '').strip().strip('\"')
        result = collect_materials(inspection, draft, folder, output_root,
                                   per_group=int(per_group), max_groups=None,
                                   fallback_dir=Path(extra).expanduser() if extra else None,
                                   mapping_mode=mapping_mode, progress=progress)
        # Replace the collector's legacy prompt with the same current UI template.
        old_prompt = Path(result['prompt'])
        new_prompt = old_prompt.with_name(Path(recommended_script_name(inspection, draft, folder_path)).with_suffix('.txt').name)
        new_prompt.write_text(make_prompt(inspection, draft, folder_path, extra_request, mapping_mode), encoding='utf-8-sig')
        if old_prompt != new_prompt:
            old_prompt.unlink()
        csv_mode = result.get('mapping_mode') == 'csv_row'
        sample_label = '대표 CSV 행 추출' if csv_mode else '실제 라벨링 파일 복사'
        note = (f"**자료 수집 완료** · 검사 오류 {result['inspection_errors']:,}행 · "
                f"대표 유형 {result['group_count']}개 · "
                f"{sample_label} {result['sample_files']}개 "
                f"(폴더 내 탐색 파일 {result['scanned_files']:,}개)")
        if result.get('fallback_hit'):
            note += f"\n\n**추가 원본 폴더에서 확인한 {'오류행' if csv_mode else '오류 파일'}: {result['fallback_hit']}건** (검사 당시 자료로 구분)"
        note += (f"\n\n**자료 수집 전용 (V1.0):** 전체 오류 {result['checked_error_rows']}행 확인 · "
                 f"최종 폴더 미발견 {result['missing_error_rows']}행 · "
                 f"매칭 불확실/기타 미확인 {result['ambiguous_error_rows']}행. "
                 "보완결과서 원본 및 사본은 수정하지 않았습니다. 미발견은 삭제 확정이 아닙니다.")
        if csv_mode:
            note += (f"\n\n**CSV 행 매핑:** 최종 폴더에서 행 확인 {result['valid_error_rows']:,}건 · 헤더 제외 1부터 시작 (Excel +1, iloc -1). "
                     "샘플은 원본 헤더 + 해당 행이며 실제 오류 재현 여부는 미검증입니다. "
                     "CSV 행/헤더 자동 수정은 현행 ⑤ JSON 엔진에서 지원하지 않습니다.")
        if result['sample_files'] == 0:
            note += ('\n\n⚠️ 복사 가능한 대표 오류 파일이 없습니다. 확인 로그를 검토해 주세요.')
        if result['group_limit_skipped']:
            note += f"\n\n⚠️ 유형 제한으로 {result['group_limit_skipped']:,}개 오류행의 유형이 제외되었습니다."
        note += ('\n\n`4_검증메타데이터/대표오류_파일매칭표.csv`에서 출처를 확인하고 '
                 '**회사/TTA 외부 공유 허용 여부를 확인한 후에만** ChatGPT에 첨부하세요.')
        return note, str(result['folder'])
    except Exception as exc:
        return f'**자료 수집 실패:** {type(exc).__name__}: {exc}', ''


def _material_progress_html(done, message, elapsed, failed=False):
    """Explicit stage-based progress; never infer processing time from elapsed time."""
    import html
    done = max(0, min(5, int(done)))
    percent = done * 20
    color = '#b91c1c' if failed else ('#15803d' if done == 5 else '#1d4ed8')
    seconds = max(0, int(elapsed))
    time_text = f'{seconds // 60:02d}:{seconds % 60:02d}'
    state = '실패' if failed else ('완료' if done == 5 else '처리 중')
    return f"""<div style="border:1px solid #94a3b8;border-radius:9px;padding:16px;background:#fff;color:#0f172a;">
      <div style="display:flex;justify-content:space-between;gap:12px;flex-wrap:wrap;font-size:16px;font-weight:700;">
        <span>{state} · 완료 단계 {done}/5 ({percent}%)</span><span>경과시간 {time_text}</span>
      </div>
      <div role="progressbar" aria-label="완료 작업 단계" aria-valuenow="{percent}" aria-valuemin="0" aria-valuemax="100" style="height:28px;margin:12px 0;background:#e2e8f0;border:1px solid #64748b;border-radius:6px;overflow:hidden;">
        <div style="width:{percent}%;height:100%;background:{color};"></div>
      </div>
      <div style="font-weight:600;">{html.escape(str(message))}</div>
      <div style="font-size:12px;margin-top:6px;color:#475569;">완료 작업 단계 기준이며 실제 오류 행 처리율이나 남은 시간 예측은 아닙니다.</div>
    </div>"""


def stream_materials_for_chatgpt(inspection_file, draft_file, folder_path, per_group,
                                 extra_folder_path=None, extra_request=None, mapping_mode="auto"):
    """Yield progress without Gradio's ETA overlay. ZIP is not part of collection."""
    import queue
    import threading
    import time
    events = queue.Queue()
    started = time.monotonic()
    done, message = 0, '입력 파일 확인 및 라벨링 폴더 탐색 중'

    def publish(stage, text):
        events.put(('progress', (stage, text)))

    def worker():
        try:
            result = collect_materials_for_chatgpt(
                inspection_file, draft_file, folder_path, per_group,
                extra_folder_path, extra_request, mapping_mode, progress=publish)
        except Exception as exc:
            result = (f'**자료 수집 실패:** {type(exc).__name__}: {exc}', '')
        events.put(('result', result))

    # Clear old collection/ZIP output and revoke old consent before starting.
    yield _material_progress_html(done, message, 0), '', '', False, '', None
    threading.Thread(target=worker, daemon=True).start()
    while True:
        try:
            kind, data = events.get(timeout=1.0)
        except queue.Empty:
            yield _material_progress_html(done, message, time.monotonic() - started), *(gr.skip() for _ in range(5))
            continue
        if kind == 'result':
            status, path = data
            success = bool(path)
            yield (_material_progress_html(5 if success else done,
                    'ChatGPT 전달용 자료 폴더 생성 완료' if success else '자료 수집 실패 · 아래 오류 내용을 확인하세요.',
                    time.monotonic() - started, failed=not success), status, path,
                    False, '', None)
            return
        done, message = data
        yield _material_progress_html(done, message, time.monotonic() - started), *(gr.skip() for _ in range(5))


def open_materials_folder(folder_path):
    """Open the current DataGuard collection directory on the local Windows PC."""
    try:
        text = str(folder_path or '').strip()
        if not text:
            return '먼저 ChatGPT 전달용 자료 폴더를 생성해 주세요.'
        path = Path(text).expanduser().resolve()
        base = (ROOT.parent / 'ChatGPT 보완 후 상태').resolve()
        if path.parent != base:
            return 'DataGuard가 생성한 전달용 자료 폴더만 열 수 있습니다.'
        if not path.is_dir() or not (path / '업로드_전_보안확인.txt').is_file():
            return '생성된 자료 폴더를 찾을 수 없습니다. 자료 폴더를 다시 생성해 주세요.'
        if sys.platform != 'win32':
            return f'Windows 파일 탐색기에서 다음 경로를 직접 여세요: `{path}`'
        os.startfile(str(path))
        return f'파일 탐색기에서 전달용 자료 폴더를 열었습니다: `{path}`'
    except (OSError, ValueError, RuntimeError) as exc:
        return f'자료 폴더 열기 실패: {exc}. 표시된 경로를 확인해 주세요.'


def create_materials_zip(folder_path, consent):
    """Package only a collected folder after explicit user approval; never upload."""
    if not consent:
        return '**ZIP 생성 중단:** 회사 자료 외부 공유 승인 및 내용 검토 확인이 필요합니다.', None
    try:
        p = _path(folder_path)
        if not p or not p.is_dir():
            raise ValueError('먼저 ⑥에서 전달용 자료 폴더를 생성해 주세요.')
        p = p.resolve()
        base = (ROOT.parent / 'ChatGPT 보완 후 상태').resolve()
        if p == base or base not in p.parents:
            raise ValueError('DataGuard가 생성한 자료 수집 결과 폴더만 ZIP으로 묶을 수 있습니다.')
        checklist = p / '업로드_전_보안확인.txt'
        if not checklist.is_file():
            raise ValueError('보안확인 안내 파일이 없습니다. 자료 폴더를 다시 생성해 주세요.')
        paths = sorted(f for f in p.rglob('*') if f.is_file() and not f.is_symlink())
        if not paths:
            raise ValueError('전달할 파일이 없습니다.')
        # A ZIP is an export of user-reviewed inputs; guard against runaway size.
        if sum(f.stat().st_size for f in paths) > 1024 * 1024 * 1024:
            raise ValueError('전체 자료가 1GB를 넘습니다. 직접 검토 후 별도로 처리하세요.')
        output = p.parent / (p.name + '_전달용.zip')
        temporary = output.with_name(output.name + '.tmp')
        try:
            with zipfile.ZipFile(temporary, 'w', zipfile.ZIP_DEFLATED, compresslevel=6) as z:
                for f in paths:
                    resolved = f.resolve()
                    if p not in resolved.parents:
                        raise ValueError(f'폴더 외부로 연결된 파일은 제외해야 합니다: {f.name}')
                    z.write(f, f.relative_to(p).as_posix())
            with zipfile.ZipFile(temporary) as z:
                if z.testzip() is not None:
                    raise ValueError('ZIP 무결성 검사 실패')
            temporary.replace(output)
        finally:
            if temporary.exists():
                temporary.unlink()
        # Serve a copy from inside the app root for Gradio's file-access policy.
        LOCAL_RUNS.mkdir(parents=True, exist_ok=True)
        downloadable = LOCAL_RUNS / (p.name + '_' + uuid.uuid4().hex[:8] + '_전달용.zip')
        shutil.copyfile(output, downloadable)
        return (f'**ZIP 생성 완료:** `{output.name}` · {len(paths)}개 파일 · '
                '무결성 검사 통과. **자동 업로드되지 않았습니다.**'), str(downloadable)
    except Exception as exc:
        return f'**ZIP 생성 실패:** {type(exc).__name__}: {exc}', None


def load_current_excel(report_inspection, report_output, matcher_inspection=None,
                       step5_output=None, matcher_folder=None):
    """Reuse valid Excel inputs; the former review CSV is not required."""
    def first_existing(*values):
        for value in values:
            path = _path(value)
            if path and path.is_file() and path.suffix.lower() == ".xlsx":
                return path
        return None

    inspection = first_existing(report_inspection, matcher_inspection)
    draft = first_existing(step5_output, report_output)
    missing = []
    if not inspection: missing.append('검사결과서')
    if not draft: missing.append('③ 초안 또는 ⑤ 결과')
    note = ('**불러오기 완료:** 검사결과서와 기존 보완결과서를 연결했습니다. 원본 Excel과 사업 ID를 확인하세요.'
            if not missing else '**일부 파일 없음:** ' + ', '.join(missing) + ' · 수동 선택할 수 있습니다.')
    return (gr.update(value=str(inspection) if inspection else None),
            gr.update(value=str(draft) if draft else None),
            matcher_folder or '', note)


def load_current_excel_for_ui(report_inspection, report_output, matcher_inspection=None,
                              step5_output=None, matcher_folder=None):
    """Incomplete upstream state must not erase or mix the current Excel pair."""
    inspection, draft, folder, note = load_current_excel(
        report_inspection, report_output, matcher_inspection, step5_output, matcher_folder)
    a, b = inspection.get('value'), draft.get('value')
    if not a or not b:
        return (gr.skip(), gr.skip(), gr.skip(),
                note + ' 기존 ④ 첨부 파일 및 폴더는 유지했습니다. 누락된 파일을 직접 선택하고 동일 사업인지 확인해 주세요.')
    a_id = re.search(r'\((\d{3})\)', Path(a).name)
    b_id = re.search(r'\((\d{3})\)', Path(b).name)
    if a_id and b_id and a_id.group(1) != b_id.group(1):
        return (gr.skip(), gr.skip(), gr.skip(),
                '**불러오기 중단:** 검사결과서와 보완결과서 사업번호가 다릅니다. 기존 ④ 입력은 유지했습니다. 동일 사업 파일을 직접 선택해 주세요.')
    return inspection, draft, folder if str(folder or '').strip() else gr.skip(), note


def build_script_help_tab(report_input=None, report_download=None, matcher_folder=None,
                          choose_folder=None, matcher_inspection=None,
                          review_csv=None, agent_csv=None, generated_csv=None,
                          step5_output=None, completed_report_state=None):
    """build_app()의 gr.Blocks 문맥 내부에서 호출."""
    gr.Markdown('### 생성형 AI 특화 검증 플러그인 작성 요청 → .py 첨부 → 공통 엔진 실행')
    gr.Markdown('TTA에 공유할 수 있는 절차 안내용입니다. **이 탭은 ChatGPT에 직접 연결되지 않으며**, '
                'ChatGPT 또는 Gemini에서 받은 특화 검증 Python 파일을 첨부합니다. 기존 전체 Python도 호환 실행할 수 있습니다.')
    gr.Markdown(PROMPT_NOTICE)
    with gr.Row():
        use_current = gr.Button('현재 ③·④ 결과 불러오기', variant='secondary')
    inspection = gr.File(label='1. TTA 검사결과서 Excel', file_types=['.xlsx'], type='filepath')
    draft = gr.File(label='2. 기존 보완결과서 Excel(③ 초안 / ⑤ 결과)', file_types=['.xlsx'], type='filepath')
    current_notice = gr.Markdown('')
    with gr.Row():
        folder = gr.Textbox(label='3. 실제 라벨링데이터 폴더 (로컬 경로)', scale=5,
                            placeholder=r'C:\...\2.라벨링데이터_1차')
        browse = gr.Button('📁 폴더 선택...', variant='secondary', scale=1)
    browse_status = gr.Markdown('')
    mapping_mode = gr.Radio(label='라벨링데이터 파일명 매핑 방식 (프롬프트·자료 수집 공통)',
                            choices=MODES, value='auto')
    mapping_hint = gr.Markdown('자동 설정: 007 사업은 CSV 행 매핑, 그 외 사업은 개별 파일 직접 매칭. CSV 행 매핑은 헤더 제외 1부터 시작 (Excel +1 / iloc -1). 다른 CSV 사업은 직접 CSV 행 방식을 선택하세요.')
    details = gr.Textbox(label='사업별 특이사항 / ChatGPT에 추가 요청할 내용', lines=3,
                         placeholder='예: 파일명에 _1차 접미사. JSON에서 shapes[*].text와 최상위 text 구분.')
    build_prompt_button = gr.Button('특화 검증 요청 프롬프트 만들기', variant='primary')
    prompt = gr.Textbox(label='ChatGPT / Gemini에 복사할 요청문', lines=19,
                        buttons=['copy'], interactive=False)
    prompt_download_button = gr.Button('요청 프롬프트 TXT 생성 / 다운로드', variant='secondary')
    prompt_download = gr.File(label='ChatGPT 요청 프롬프트 (.txt)', interactive=False)
    gr.Markdown('**주의:** 코드 생성에는 ChatGPT가 실제 파일 내용을 알아야 합니다. '
                '로컬 경로 문자열만으로는 파일을 열 수 없습니다. '
                '회사 정책이 허용하는 자료만 첨부하거나 비식별 샘플을 사용하세요.')
    # DATAGUARD_CHATGPT_MATERIALS_V02
    gr.Markdown('---\n### 생성형 AI 전달용 자료 폴더 자동 생성')
    gr.Markdown('위에서 선택한 **검사결과서 Excel + 보완결과서 초안 + 라벨링 폴더**를 그대로 이용합니다. '
                '선택한 매핑 방식으로 대표 유형별 실제 파일 또는 CSV 행을 수집합니다. '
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
    material_progress = gr.HTML(value='', elem_id='stage4-material-progress')
    material_status = gr.Markdown('')
    material_path = gr.Textbox(label='생성된 자료 폴더 (Windows 파일 탐색기에서 열기)',
                               interactive=False, buttons=['copy'])
    open_materials_button = gr.Button('📂 생성된 자료 폴더 열기 (현재 PC)', variant='secondary')
    open_materials_status = gr.Markdown('')
    with gr.Row():
        zip_consent = gr.Checkbox(label='회사/TTA 외부 공유 승인 및 파일 내용·개인정보 검토를 완료했습니다.', value=False)
        zip_button = gr.Button('전달용 ZIP 생성', variant='secondary')
    zip_status = gr.Markdown('')
    zip_download = gr.File(label='전달용 ZIP 다운로드', interactive=False)
    gr.Markdown('**저장 위치:** DataGuard 프로젝트 상위 폴더의 `ChatGPT 보완 후 상태` 하위. '
                '검사결과서·보완결과서·대표 실제 라벨링 파일·오류 매칭표·요청 프롬프트가 들어 있습니다. '
                '**외부 ChatGPT에 자동 전송하지 않습니다.**')

    gr.Markdown('---\n### 생성형 AI가 작성한 특화 .py 첨부 및 검토')
    uploaded = gr.File(label='생성형 AI에서 받은 특화 Python 파일 (.py)', file_types=['.py'], type='filepath')
    review = gr.Button('코드 내용 확인', variant='secondary')
    status = gr.Markdown('')
    code = gr.Code(label='첨부한 Python 코드 미리보기 (실행 전 직접 검토)',
                   language='python', interactive=False, lines=19)
    reviewed = gr.State({})
    save_name = gr.Textbox(label='보관 파일명 (기본값: 첨부한 원본 .py 파일명)', interactive=True)
    gr.Markdown('저장 위치: Windows 바탕화면 → 파이썬 코드 폴더. 동일 이름의 다른 파일은 덮어쓰지 않습니다.')
    save = gr.Button('확인한 .py 로컬 보관', variant='secondary')
    save_status = gr.Markdown('')
    saved_file = gr.File(label='보관된 .py 다운로드', interactive=False)
    open_script_archive_button = gr.Button('📂 파이썬 코드 폴더 열기 (현재 PC)', variant='secondary')
    open_script_archive_status = gr.Markdown('')
    gr.Markdown('---\n### 선택: 공통 엔진 + 특화 Python 로컬 실행')
    gr.Markdown('⚠️ **보안 위험:** ChatGPT가 작성한 코드는 실수나 위험한 파일 작업을 포함할 수 있습니다. '
                'Python 코드는 완전한 샌드박스로 격리되지 않습니다. '
                '회사 승인 및 백업을 완료하고, 코드 전체를 직접 검토한 뒤 실행하세요. '
                '**첨부·미리보기·보관 단계에서는 코드가 실행되지 않습니다.**')
    approved = gr.Checkbox(label='코드 전체를 확인했고, 회사 데이터 처리 및 이 PC에서의 실행을 승인합니다.', value=False)
    timeout = gr.Number(label='실행 제한 시간(분)', value=10, minimum=1, maximum=60, precision=0)
    run = gr.Button('검토 완료한 .py 실행 (공통 엔진 / 기존 코드 호환)', variant='secondary')
    execution_progress = gr.HTML(value='', elem_id='stage4-execution-progress')
    result = gr.Markdown('')
    gr.Markdown('저장 위치: Windows 바탕화면 → 보완결과서 집합 폴더. 검증에 성공한 결과만 자동 보관하며, 동일 이름의 다른 파일은 덮어쓰지 않습니다.')
    output = gr.File(label='새로 생성된 보완결과서 Excel', interactive=False)
    open_report_archive_button = gr.Button('📂 보완결과서 집합 폴더 열기 (현재 PC)', variant='secondary')
    open_report_archive_status = gr.Markdown('')
    logs = gr.Textbox(label='Python 실행 로그 (마지막 12,000자)', lines=9, interactive=False)

    # The legacy review_csv/agent_csv/generated_csv keyword parameters are
    # accepted for compatibility with v18 callers, but no longer used.
    if (report_input is not None and report_download is not None and matcher_folder is not None
            and matcher_inspection is not None and step5_output is not None):
        use_current.click(
            load_current_excel_for_ui,
            inputs=[report_input, report_download, matcher_inspection, step5_output, matcher_folder],
            outputs=[inspection, draft, folder, current_notice])
    elif report_input is not None and report_download is not None and matcher_folder is not None:
        use_current.click(
            lambda a, b, c: load_current_excel_for_ui(a, b, matcher_folder=c),
            inputs=[report_input, report_download, matcher_folder],
            outputs=[inspection, draft, folder, current_notice])
    else:
        use_current.click(lambda: (gr.skip(), gr.skip(), gr.skip(), '불러올 결과가 없습니다. 기존 입력은 유지했습니다. 파일을 직접 선택할 수 있습니다.'),
                          outputs=[inspection, draft, folder, current_notice])
    if choose_folder is not None:
        browse.click(choose_folder, inputs=[folder], outputs=[folder, browse_status], concurrency_limit=1)
    for button in (build_prompt_button, prompt_download_button):
        button.click(export_prompt, [inspection, draft, folder, details, mapping_mode], [prompt, prompt_download])
    for component in (inspection, draft, folder, details, mapping_mode):
        component.change(lambda: ('', None, '', '', '', False, '', None), outputs=[prompt, prompt_download, material_progress, material_status, material_path, zip_consent, zip_status, zip_download])
    for component in (material_alt_folder, material_count):
        component.change(lambda: ('', '', '', False, '', None), outputs=[material_progress, material_status, material_path, zip_consent, zip_status, zip_download])
    material_path.change(lambda: (False, '', None, ''), outputs=[zip_consent, zip_status, zip_download, open_materials_status])
    open_materials_button.click(open_materials_folder, inputs=[material_path],
                                outputs=[open_materials_status], concurrency_limit=1, queue=False)
    if choose_folder is not None:
        material_alt_browse.click(choose_folder, inputs=[material_alt_folder],
                                 outputs=[material_alt_folder, material_alt_status], concurrency_limit=1)
    material_button.click(
        stream_materials_for_chatgpt,
        inputs=[inspection, draft, folder, material_count, material_alt_folder, details, mapping_mode],
        outputs=[material_progress, material_status, material_path, zip_consent, zip_status, zip_download],
        concurrency_limit=1, show_progress='hidden')

    zip_button.click(create_materials_zip, inputs=[material_path, zip_consent],
                     outputs=[zip_status, zip_download], concurrency_limit=1)
    def review_with_filename(file):
        message, content, state = preview_script(file)
        return message, content, state, state.get('filename', ''), False, '', None
    review.click(review_with_filename, [uploaded], [status, code, reviewed, save_name, approved, save_status, saved_file])
    uploaded.change(lambda: ('', '', {}, False, '', '', None), outputs=[status, code, reviewed, approved, save_name, save_status, saved_file])
    save.click(save_script, [uploaded, reviewed, save_name], [save_status, saved_file])
    open_script_archive_button.click(open_saved_script_folder, inputs=[],
                                     outputs=[open_script_archive_status], concurrency_limit=1, queue=False)
    open_report_archive_button.click(open_archived_report_folder, inputs=[],
                                     outputs=[open_report_archive_status], concurrency_limit=1, queue=False)
    # Both paths keep the existing ⑤ hand-off, clearing old output at run start.
    run_inputs = [uploaded, reviewed, approved, inspection, folder, draft, timeout]
    run_outputs = [execution_progress, result, output, logs]
    if completed_report_state is not None:
        run.click(stream_uploaded_script, run_inputs, run_outputs + [completed_report_state],
                  concurrency_limit=1, show_progress='hidden')
    else:
        run.click(stream_uploaded_script_no_forward, run_inputs, run_outputs,
                  concurrency_limit=1, show_progress='hidden')
