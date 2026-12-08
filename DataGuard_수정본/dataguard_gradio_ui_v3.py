"""DataGuard — 누적 구축용 Rule KB UI v0.5.3.

화면은 ① 검사결과서 등록, ② 불일치 규칙 승인 두 탭만 제공한다.
파일/시트 미리보기·시연용 오류 및 결과서 UI를 제거했다.
규칙 등록은 기존 extract_rules.run(), 승인은 별도 오버레이에만 저장한다.
"""
from __future__ import annotations

import importlib.util
import csv
import hashlib
import json
import os
from pathlib import Path
import re
import threading
import sys

import gradio as gr
import pandas as pd

KB_ROOT = Path(os.environ.get('DATAGUARD_RULE_KB_DIR',
    str(Path(__file__).resolve().parent / 'DataGuard_RuleKB_v01'))).resolve()
USER_ROOT = KB_ROOT.parent / 'DataGuard_RuleKB_UserBuilt'
WORKSPACES = [('새로 구축하는 사전 (누적)', 'new'), ('기존 사전 (참고·갱신)', 'existing')]


def data_root(workspace: str) -> Path:
    return KB_ROOT if workspace == 'existing' else USER_ROOT
_LOCK = threading.RLock()
VIEW_COLS = ['사업ID', '그룹', '항목 경로', '규칙 셀', '설정', '구축기업 규칙', '검사 규칙', '처리 상태']


def _load_backend(module_name: str):
    path = KB_ROOT / f'{module_name}.py'
    if not path.exists():
        raise FileNotFoundError(f'{module_name}.py를 찾지 못했습니다: {path}')
    spec = importlib.util.spec_from_file_location(f'dg_ui_{module_name}', path)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def _txt(value):
    if value is None:
        return '(빈 셀)'
    return str(value)


def _view_conflicts(workspace='new'):
    approval = _load_backend('rule_approval')
    return approval.list_conflicts(data_root(workspace))


def _registration_warnings(catalog: dict, extractor) -> list[str]:
    """Flag suspicious entries created by earlier versions, without deleting data."""
    projects = catalog.get("projects", {})
    problems = []
    fingerprints = {}
    for pid, data in sorted(projects.items()):
        basename = data.get("source_workbook", "")
        if basename:
            try:
                true_id = extractor.identify_project_id(Path(basename), {"projects": {}})
                if true_id != pid:
                    problems.append(f"{pid} (실제 파일명은 {true_id}번)")
            except ValueError:
                # Unknown filename alone isn't proof of a wrong registration.
                pass
        digest = data.get("source_sha256")
        if digest:
            fingerprints.setdefault(digest, []).append(pid)
    for ids in fingerprints.values():
        if len(ids) > 1:
            problems.append("동일한 원본으로 등록된 사업: " + ", ".join(sorted(ids)))
    return problems


def _summary(rows, workspace):
    catalog = data_root(workspace) / 'catalog.json'
    audit = data_root(workspace) / 'audit.json'
    if not catalog.is_file() or not audit.is_file():
        return '**등록된 사업 0개** · 검사결과서 Excel을 등록해 주세요.'
    c = json.loads(catalog.read_text(encoding='utf-8'))
    a = json.loads(audit.read_text(encoding='utf-8'))
    active = sum(r['status'].startswith('승인됨') for r in rows)
    pending = len(rows) - active
    info = (f"**사업 {len(c.get('projects', {}))}개 · 그룹 {a.get('groups', 0)}개 · "
            f"규칙 항목 {a.get('rule_rows', 0)}개**  \n"
            f"불일치 {len(rows)}건 (승인 {active} · 검토 대기 {pending})")
    issues = _registration_warnings(c, _load_backend('extract_rules'))
    if issues:
        info += ("  \n**⚠️ 이전에 잘못 연결된 사업이 있어요:** " + "; ".join(issues) +
                 "  \n해당 사업의 **실제 검사결과서**를 업로드하면 교체할 수 있어요.")
    return info


def _table(rows):
    return pd.DataFrame([[
        r['project_id'], r['group_id'], r['path'] or '(연결되지 않음)',
        r['cell'], r['setting'], _txt(r['company']),
        _txt(r['inspection']), r['status']
    ] for r in rows], columns=VIEW_COLS)


def _choices(rows):
    return [f"{r['key']} | {r['path'] or r['setting']}" for r in rows]


def _key(label):
    return (label or '').split(' | ', 1)[0]


def refresh(workspace='new', selected=None):
    with _LOCK:
        rows = _view_conflicts(workspace)
        choices = _choices(rows)
        picked = selected if selected in choices else (choices[0] if choices else None)
        return (_summary(rows, workspace), _table(rows),
                gr.update(choices=choices, value=picked))


def on_uploaded_files(files, workspace='new'):
    """Detect each uploaded workbook ID; show manual input ONLY when unknown.

    This is a UI convenience only. Registration independently validates source identity.
    """
    paths = [Path(x) for x in (files if isinstance(files, list) else ([files] if files else []))]
    if not paths:
        return gr.update(value='', visible=False), ''
    extractor = _load_backend('extract_rules')
    catalog = data_root(workspace) / 'catalog.json'
    existing = (json.loads(catalog.read_text(encoding='utf-8'))
                if catalog.is_file() else {'projects': {}})
    recognized, unknown = [], []
    for p in paths:
        try:
            pid = extractor.identify_project_id(p, existing)
            recognized.append(f'{pid} ({p.name})')
        except ValueError:
            unknown.append(p.name)
    if unknown:
        if len(paths) == 1:
            return (gr.update(value='', visible=True),
                    '사업 ID 자동 인식 실패 · 아래에 사업 번호(예: 99)를 직접 입력해 주세요.')
        return (gr.update(value='', visible=False),
                '일부 파일의 사업 ID를 인식할 수 없습니다. 파일명 앞에 (099)처럼 번호를 붙여서 다시 업로드해 주세요: '
                + ', '.join(unknown))
    return gr.update(value='', visible=False), '인식한 사업: ' + ', '.join(x.split(' (')[0] for x in recognized)


def register_workbooks(files, workspace='new', project_id_override=''):
    paths = [Path(x) for x in (files if isinstance(files, list) else ([files] if files else []))]
    if not paths:
        return (*refresh(workspace), '검사결과서 Excel을 선택해 주세요.', gr.update(), gr.update())
    invalid = [p.name for p in paths if not p.is_file() or p.suffix.lower() != '.xlsx'
               or '검사결과서' not in p.name]
    if invalid:
        return (*refresh(workspace), '검사결과서(.xlsx)만 등록할 수 있습니다: ' + ', '.join(invalid),
                gr.update(), gr.update())
    try:
        with _LOCK:
            root = data_root(workspace)
            catalog_file = root / 'catalog.json'
            old_projects = (json.loads(catalog_file.read_text(encoding='utf8')).get('projects', {})
                            if catalog_file.is_file() else {})
            extractor = _load_backend('extract_rules')
            manual = (project_id_override or '').strip() or None
            # An automatically identifiable file ALWAYS takes priority over a stale
            # textbox value from the previous upload. Manual ID is fallback only.
            detected = []
            for p in paths:
                try:
                    pid = extractor.identify_project_id(p, {'projects': old_projects})
                    detected.append((p, pid, False))
                except ValueError as exc:
                    if '식별하지 못했습니다' not in str(exc):
                        raise  # A contradictory filename is NOT a manual-ID case.
                    detected.append((p, None, True))
            if manual and len(paths) > 1:
                raise ValueError('사업 ID 직접 입력은 Excel 파일 1개일 때만 사용할 수 있습니다.')
            if len(paths) > 1 and any(unknown for _, _, unknown in detected):
                raise ValueError('사업 ID가 없는 파일은 먼저 (099)처럼 번호를 붙여 다시 올려주세요.')
            resolved = [(p, pid if pid is not None else extractor.identify_project_id(
                            p, {'projects': old_projects}, manual))
                        for p, pid, _ in detected]
            # Pass manual ID to the extractor only when it actually was needed;
            # for known files, never reinterpret or overwrite the true ID.
            override_for_extractor = (manual if any(x[2] for x in detected) else None)
            ids = [pid for _, pid in resolved]
            if len(ids) != len(set(ids)):
                raise ValueError('동일 사업의 검사결과서를 한 번에 두 개 등록할 수 없습니다.')
            unchanged, pending = [], []
            for p, pid in resolved:
                digest = hashlib.sha256(p.read_bytes()).hexdigest()
                if old_projects.get(pid, {}).get('source_sha256') == digest:
                    unchanged.append(pid)
                else:
                    # Cross-business deduplication, but tolerate legacy bad entries
                    # when the genuine project is about to replace its wrong data.
                    for other_pid, old in old_projects.items():
                        if other_pid != pid and old.get('source_sha256') == digest:
                            raise ValueError(
                                f'{pid}번 파일이 이미 {other_pid}번으로 등록되어 있습니다. '
                                '실제 검사결과서를 확인해 주세요.'
                            )
                    pending.append((p, pid))
            if pending:
                _, audit = extractor.run([p for p, _ in pending], root, merge=True,
                                         project_id_override=override_for_extractor)
            else:
                audit = json.loads((root / 'audit.json').read_text(encoding='utf-8'))
            added = [pid for _, pid in pending if pid not in old_projects]
            updated = [pid for _, pid in pending if pid in old_projects]
            state = refresh(workspace)
            group_infos = []
            saved = json.loads((root / 'catalog.json').read_text(encoding='utf8'))['projects']
            for _, pid in resolved:
                proj = saved[pid]
                n_groups = len(proj['groups'])
                n_rules = sum(g['rule_count'] for g in proj['groups'].values())
                group_infos.append(f"{pid} {proj['name']} ({n_groups}그룹 · {n_rules}항목)")
        parts = []
        if added:
            parts.append('신규 등록 ' + ', '.join(added))
        if updated:
            parts.append('기존 사업 갱신 ' + ', '.join(updated))
        if unchanged:
            parts.append('동일 파일 건너뜀 ' + ', '.join(unchanged))
        return (*state, '✅ ' + ' · '.join(parts) + '  \n' + '  \n'.join(group_infos),
                gr.update(value=None), gr.update(value='', visible=False))
    except Exception as exc:
        return (*refresh(workspace), f'등록 실패: {type(exc).__name__}: {exc}',
                gr.update(), gr.update())


def conflict_detail(choice, workspace):
    key = _key(choice)
    row = next((r for r in _view_conflicts(workspace) if r['key'] == key), None)
    if row is None:
        return '', '', '', '확인할 규칙을 선택해 주세요.'
    info = (f"**{row['project_id']}번 / 그룹 {row['group_id']} / {row['path'] or '항목 미연결'}**  \n"
            f"설정: `{row['setting']}` · 원본 셀: `{row['cell']}` · **{row['status']}**")
    if not row['approvable']:
        info += ('  \n이 항목은 현재 승인 후 자동 검사 활성화를 지원하지 않아 '\
                 '**수동 확인 대상**이야.')
    else:
        info += '  \n승인 전 두 원본 규칙을 확인하고, 적용할 출처와 근거를 기록해.'
    if row['setting'] == 'pattern' and row['inspection'] == r'^\d{5}.jpg$':
        info += ('  \n⚠️ 검사 규칙 `^\\d{5}.jpg$`에서 확장자 앞의 `.`는 임의의 한 문자와도 일치해. '
                 '정확한 점을 의미하려면 원본 규칙에서 `\\.jpg`로 정정해야 해.')
    return _txt(row['company']), _txt(row['inspection']), row['status'], info


def change_decision(choice, source, reviewer, reason, acknowledged, action, workspace):
    key = _key(choice)
    if not key:
        return (*refresh(workspace, choice), '먼저 규칙을 선택해 주세요.')
    if not acknowledged:
        return (*refresh(workspace, choice), '원본 두 값을 확인했는지 체크해 주세요.')
    try:
        with _LOCK:
            backend = _load_backend('rule_approval')
            if action == 'approve':
                rec = backend.approve_conflict(data_root(workspace), key, source, reviewer, reason)
                message = (f"승인 기록 완료 · {key} · "
                           f"{'검사 규칙' if source == 'inspection' else '구축기업 규칙'} 선택. "
                           '이 값은 읽기 전용 검증기에서만 적용되고 원본 JSON은 그대로 유지돼.')
            else:
                backend.revoke_conflict(data_root(workspace), key, reviewer, reason)
                message = f'승인 철회 완료 · {key} · 해당 검사는 다시 보류돼.'
            state = refresh(workspace, choice)
        return (*state, message)
    except Exception as exc:
        return (*refresh(workspace, choice), f'처리 실패: {type(exc).__name__}: {exc}')



def create_report(inspection_file, round_number):
    """③ Create the inspection-only draft. Never read or apply ④ evidence here."""
    if not inspection_file:
        return '검사결과서 Excel을 선택해 주세요.', None
    try:
        root = Path(__file__).resolve().parent
        module_path = root / '5. ExcelReport' / 'report_generator.py'
        spec = importlib.util.spec_from_file_location('dataguard_report_generator', module_path)
        module = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(module)
        result = module.generate_report(inspection_file, round_no=int(round_number or 1))
        status = (f"**초안 생성 완료 — {result['project_id']}번**  \n"
                  f"규칙 {result['groups']}개 그룹 · 오류 목록 {result['issues']:,}건 · "
                  "보완 완료 0건  \n"
                  "검사결과서 기준 초안입니다. 실제 수정·검증 결과는 ⑤·⑥에서 반영합니다.")
        status = (f"**③ 생성기: {result.get('generator_version', '확인 불가')}**  \n" + status)
        if result.get('warnings'):
            status += '\n**검사결과서 집계 불일치(검토 필요):** ' + ' / '.join(result['warnings'][:8])
        return status, result['path']
    except Exception as exc:
        return f'초안 생성 실패: {type(exc).__name__}: {exc}', None


def prepare_correction_plan(inspection, source_mode, folder_path, zip_file):
    """⑤ 전 사업 공통 검증 CSV 및 명시적 수정계획 생성 (원본 불변)."""
    if not inspection:
        return '검사결과서 Excel이 필요합니다.', None, None, None
    try:
        msg, _, evidence_csv, _ = inspect_before_after(
            inspection, source_mode, folder_path, zip_file, False)
        if not evidence_csv:
            raise ValueError(msg)
        root=Path(__file__).resolve().parent
        import importlib.util as ilu
        path=root/'1. RuleEngine'/'approved_data_editor.py'
        spec=ilu.spec_from_file_location('dg_approved_editor',path)
        mod=ilu.module_from_spec(spec);spec.loader.exec_module(mod)
        out=mod.make_plan(evidence_csv,root/'1. RuleEngine'/'outputs'/'approved_plans')
        c=out['counts']
        summary=(f'**⑤ 수정계획 생성 완료** · 오류행 {len(out["rows"]):,}건 · '
                 f'명시적 수정 후보 {c.get("변경 후보",0):,}건 · '
                 f'검토 필요 {c.get("수정값 검토 필요",0)+c.get("확인 필요",0):,}건  \n'
                 '**CSV의 `수정값(JSON)`과 `수정 승인` 열을 확인한 후 승인된 행만 반영됩니다.** '
                 '예: 문자열 수정값은 `"유사 백태"`처럼 JSON 문자열로 입력하고, 승인에는 `Y` 입력. '
                 '초안 문장이 모호하면 자동 수정값을 만들지 않습니다.')
        return summary, out['path'], evidence_csv, pd.DataFrame(out['rows'][:40])
    except Exception as exc:
        return f'⑤ 검증/수정계획 실패: {type(exc).__name__}: {exc}', None, None, None


def execute_approved_plan(plan_csv, source_mode, folder_path, user_approval):
    """수정 계획 승인을 받은 경우에만 원본 밖 별도 디렉터리에 수정본 생성."""
    if source_mode!='folder':
        return 'ZIP은 읽기 전용입니다. 수정하려면 라벨링 데이터를 로컬 폴더로 준비하세요.', None, None
    if not plan_csv or not folder_path:
        return '라벨링 폴더와 검토 완료한 수정계획 CSV가 필요합니다.',None,None
    try:
        from datetime import datetime
        from uuid import uuid4
        root=Path(__file__).resolve().parent
        spec=importlib.util.spec_from_file_location('dg_edit_apply',root/'1. RuleEngine'/'approved_data_editor.py')
        mod=importlib.util.module_from_spec(spec);spec.loader.exec_module(mod)
        output=root/'local_runs'/'approved_corrections'/(datetime.now().strftime('%Y%m%d_%H%M%S')+'_'+uuid4().hex[:6])
        result=mod.apply_plan(plan_csv,folder_path,output/'수정본_라벨링데이터',bool(user_approval))
        c=result['counts']
        return (f'**수정본 생성 결과** · 실제 수정·재검증 {c.get("실제 수정·재검증 완료",0):,}건 · '
                f'이미 동일값 {c.get("이미 동일값 · 변경 없음",0):,}건 · '
                f'그 외 {sum(v for k,v in c.items() if k not in ("실제 수정·재검증 완료","이미 동일값 · 변경 없음")):,}건  \n'
                f'원본은 변경하지 않았습니다. 수정본 폴더: `{result["output_dir"]}`'), result['csv'], result['csv']
    except Exception as exc:
        return f'수정 실패: {type(exc).__name__}: {exc}',None,None


def apply_verified_review(inspection, draft_report, verified_csv):
    """⑥ 재검증한 기록만 Excel에 반영. 외부/로컬 LLM 비사용."""
    if not inspection or not draft_report or not verified_csv:
        return '검사결과서·③ 초안 Excel·⑤ 수정검증로그 CSV가 모두 필요합니다.',None
    try:
        from datetime import datetime
        from uuid import uuid4
        root=Path(__file__).resolve().parent
        bridge_path=root/'5. ExcelReport'/'evidence_report_bridge.py'
        spec=importlib.util.spec_from_file_location('dg_verified_bridge',bridge_path)
        bridge=importlib.util.module_from_spec(spec);spec.loader.exec_module(bridge)
        target=root/'5. ExcelReport'/'outputs'/'verified'/(datetime.now().strftime('%Y%m%d_%H%M%S')+'_'+uuid4().hex[:7])
        result=bridge.apply_evidence(report_path=draft_report,inspection_path=inspection,
                                     evidence_csv=verified_csv,output_dir=target)
        stats=result['statistics']
        return (f'**⑥ Excel 반영 완료 — 사업 {result["project_id"]}**  \n'
                f'수정본 재검증 완료 {stats.get("실제 수정·재검증 완료",0):,}건 · '
                f'확인 대기 {stats.get("검토 대기",0):,}건. '
                '구문규칙 시트·검사결과서·원본 라벨링데이터는 보존했습니다.'),result['path']
    except Exception as exc:
        return f'⑥ Excel 반영 실패: {type(exc).__name__}: {exc}',None


def choose_local_folder(current_path):
    """Open the Windows native folder picker on this SAME PC as the Gradio server."""
    if sys.platform != 'win32':
        return gr.update(), '폴더 선택 팝업은 Windows 로컬 실행에서 지원합니다. 경로 직접 입력은 가능합니다.'
    try:
        import tkinter as tk
        from tkinter import filedialog
        parent = tk.Tk()
        parent.withdraw()
        parent.attributes('-topmost', True)
        parent.update()
        start = str(current_path or '').strip().strip('"')
        if not Path(start).is_dir():
            start = str(Path.home())
        try:
            selected = filedialog.askdirectory(parent=parent, title='DataGuard 라벨링데이터 폴더 선택',
                                               initialdir=start, mustexist=True)
        finally:
            parent.destroy()
        if selected:
            return gr.update(value=selected), f'선택된 로컬 폴더: `{selected}`'
        return gr.update(), '폴더 선택을 취소했습니다.'
    except Exception as exc:
        return gr.update(), (f'Windows 폴더 선택 팝업을 열지 못했습니다: {type(exc).__name__}. '
                             '프로그램이 사용자 PC의 Windows 데스크톱에서 실행되는지 확인하세요.')


def match_error_files(inspection_file, source_mode, folder_path, zip_file):
    """⑤ 로컬/ZIP 파일 매칭. 검사결과서와 라벨링 원본을 읽기 전용으로 취급."""
    empty = pd.DataFrame(columns=['규칙그룹', '파일명(원문)', '검사 항목', '매칭상태', '실제 데이터 위치'])
    if not inspection_file:
        return '검사결과서 Excel을 올려 주세요.', empty, None, None
    try:
        root = Path(__file__).resolve().parent
        module_path = root / '1. RuleEngine' / 'data_loader_matcher.py'
        spec = importlib.util.spec_from_file_location('dataguard_data_loader_matcher', module_path)
        module = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(module)
        if source_mode == 'folder':
            if not (folder_path or '').strip():
                raise ValueError('로컬 라벨링데이터 폴더 경로를 입력해 주세요.')
            src = folder_path.strip().strip('"')
        else:
            if not zip_file:
                raise ValueError('ZIP 파일을 올려 주세요.')
            src = zip_file
        result = module.run(
            inspection_path=inspection_file,
            source_path=src,
            mode=source_mode,
            output_dir=root / '1. RuleEngine' / 'outputs' / 'file_matching',
        )
        info = result['summary']
        counter = info['status_counts']
        summary = (f"**사업 {info['project_id']} · 지적 오류 {info['issues']:,}건 · "
                   f"실제 파일 {info['file_count']:,}개**  \n"
                   f"일치 {counter.get('일치', 0):,}건 · 파일 없음 {counter.get('파일 없음', 0):,}건 · "
                   f"동일 파일명 중복 {counter.get('동일 파일명 중복', 0):,}건 · "
                   f"기타 {sum(v for k,v in counter.items() if k not in ('일치','파일 없음','동일 파일명 중복')):,}건  \n"
                   f"**서로 다른 실제 파일 매칭:** {info['unique_matched_files']:,}개 · "
                   "원본 데이터 변경 없음")
        preview_cols = ['규칙그룹','오류구분','검사결과서 행','파일명(원문)',
                        '검사 항목','매칭상태','실제 데이터 위치']
        show = pd.DataFrame(result['rows'][:150], columns=preview_cols)
        return summary, show, result['csv'], result['json']
    except Exception as exc:
        return f'파일 연결 실패: {type(exc).__name__}: {exc}', empty, None, None



def inspect_before_after(inspection_file, source_mode, folder_path, zip_file,
                         final_dataset_missing_is_removed=False):
    """⑤ actual field values + rule-based correction instructions (NEVER mark completed)."""
    cols = ['파일명(원문)', '행표기', '검사 프로퍼티', '현재 검증 상태',
            '보완 전(실제값/미리보기)', '보완 후(규칙상 요구사항/초안)', '담당자 조치']
    empty = pd.DataFrame(columns=cols)
    if not inspection_file:
        return '검사결과서를 업로드해 주세요.', empty, None, None
    try:
        root = Path(__file__).resolve().parent
        module_path = root / '1. RuleEngine' / 'rule_evidence_inspector.py'
        sys.path.insert(0, str(module_path.parent))
        spec = importlib.util.spec_from_file_location('dataguard_evidence_inspector', module_path)
        module = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(module)
        source = (folder_path or '').strip().strip('"') if source_mode == 'folder' else zip_file
        if not source:
            raise ValueError('로컬 폴더 경로 또는 ZIP 파일을 지정해 주세요.')
        result = module.analyze(
            inspection=inspection_file, source=source, mode=source_mode,
            output_dir=root / '1. RuleEngine' / 'outputs' / 'evidence_review',
            treat_absent_as_removed=bool(final_dataset_missing_is_removed),
        )
        a = result['summary']
        counts = a['evidence_status_counts']
        warning = ''
        match = re.search(r'\((\d{1,4})\)', str(inspection_file).split('/')[-1])
        if match and source_mode == 'folder':
            pid = match.group(1).zfill(3)
            for other in re.findall(r'(?<!\d)0*(\d{2,4})(?!\d)\s*[.。]', str(source)):
                if other.zfill(3) != pid:
                    warning = f'  \n⚠️ 검사결과서 {pid}와 폴더의 사업 번호가 다른 것 같아 경로를 확인해 주세요.'
                    break
        message = (f"**사업 {a['project_id']} · 오류 {a['issues']:,}건 검토**  \n"
                   f"실제 규칙 위반 {counts.get('현재 규칙 위반',0):,}건 · "
                   f"현재 규칙 통과 {counts.get('현재 규칙 통과',0):,}건 · "
                   f"삭제·제외 간주 {counts.get('삭제·제외 간주(최종 폴더 부재)',0):,}건 · "
                   f"추가 확인 필요 {sum(v for k,v in counts.items() if k not in ('현재 규칙 위반','현재 규칙 통과','삭제·제외 간주(최종 폴더 부재)')):,}건  \n"
                   f"**원본 불변 · 보완 완료 0건** · 보완 후 칸은 수정 지시 초안" + warning)
        return message, pd.DataFrame(result['rows'][:40], columns=cols), result['csv'], result['json']
    except Exception as exc:
        return f'보완 전후 검토 실패: {type(exc).__name__}: {exc}', empty, None, None

def dg_exclusion_policy_update(report):
    """CSV 사업의 파일 제외 정책을 자동 비활성화한다."""
    if not report:
        return gr.update(value=False, interactive=False)

    try:
        from csv_row_mapping import resolve_mode

        is_csv = resolve_mode(report) == 'csv_row'

        return gr.update(
            value=False,
            interactive=not is_csv
        )

    except Exception:
        return gr.update(
            value=False,
            interactive=False
        )


def dg_report_changed(report):
    """보고서 변경 시 기존 계획과 파일 제외 정책 초기화."""
    return (
        *dg_clear_generated_plan(),
        dg_exclusion_policy_update(report)
    )


def dg_prepare_from_report(report,folder,exclude_missing=False):
    if not report or not folder:
        return '④ 보완결과서 Excel과 실제 라벨링 데이터 폴더를 지정하세요.',None,pd.DataFrame()
    try:
        from csv_row_mapping import resolve_mode
        is_csv = resolve_mode(report) == 'csv_row'
        if is_csv:
            from dataguard_csv_report_editor import make_plan
        else:
            from dataguard_report_data_editor import make_plan
        from datetime import datetime
        from uuid import uuid4
        root=Path(__file__).resolve().parent/'local_runs'/'report_edit_plans'/(datetime.now().strftime('%Y%m%d_%H%M%S')+'_'+uuid4().hex[:6])
        # CSV 행 식별자는 개별 파일 제외 대상이 아니다.
        # 이전 JSON 사업의 체크박스 상태가 남아 있어도
        # CSV 사업에서는 파일 제외 정책을 적용하지 않는다.
        if is_csv:
            exclude_missing = False
        r=make_plan(report,folder,root) if is_csv else make_plan(report,folder,root,exclude_missing=exclude_missing)
        c=r['counts']
        return (f'**수정계획 생성 완료** · 보고서 오류행 {c["전체 오류행"]:,}건 · '
                f'수정 후보 오류행 {c["수정 후보"]:,}건 · 확인 필요 {c["확인 필요"]:,}건.  '
                + (f'실제 CSV 수정 작업 {c["수정 작업"]:,}개. 컬럼 변경은 전체 행에 적용됩니다. ' if is_csv else '')
                + '**아직 실제 데이터는 수정되지 않았습니다.** ' + ('수정계획과 영향 범위를 검토하세요. 전체 일괄 승인 또는 개별 승인을 선택할 수 있습니다.' if is_csv else 'JSON 수정계획은 기존 승인 방식으로 검토하세요.')),r['path'],pd.DataFrame(r['rows'][:40])
    except Exception as e:
        return f'⑤ 대조 실패: {type(e).__name__}: {e}',None,pd.DataFrame()




def dg_prepare_approval(report, folder, exclude_missing=False):
    """생성한 수정계획을 세션 상태에 자동 연결한다."""

    from dataguard_full_dataset import sha256, read_csv

    try:

        report_hash = sha256(report) if report else None

        msg, plan, preview = dg_prepare_from_report(report, folder, exclude_missing)

        if not plan:
            return msg, None, preview, None, None, False, None, ""

        if sha256(report) != report_hash:
            raise ValueError("계획 생성 중 보완결과서가 변경되었습니다.")

        plan_hash = sha256(plan)
        columns, rows = read_csv(plan)

        if sha256(plan) != plan_hash:
            raise ValueError("수정계획을 읽는 중 파일 변경 감지")

        candidates = [
            row for row in rows
            if row.get("현재 상태") == "수정 후보 · 승인 대기"
        ]

        state = {
            "path": str(Path(plan).resolve()),
            "plan_sha256": plan_hash,
            "report_sha256": report_hash,
            "source": str(Path(folder).resolve()),
        }

        from csv_row_mapping import resolve_mode

        if resolve_mode(report) == "csv_row":

            from collections import Counter

            operations = Counter(
                row.get("작업", "") for row in candidates
            )

            msg += "\n\n**수정 작업별 집계:** " + " · ".join(
                f"{kind} {count:,}건"
                for kind, count in operations.items()
            )

            preview = pd.DataFrame(rows[:200])

        if not resolve_mode(report) == 'csv_row':
            msg += f"\n\n**파일 제외 승인 후보: {sum(r.get('처리 유형')=='EXCLUDE_FILE' for r in candidates)}건** (이미 제외된 파일만 확인)"
        msg += (
            f"\n\n**일괄 승인 대상: {len(candidates):,}건**  \n"
            "전체 일괄 승인 시 수정계획 CSV 재업로드는 필요하지 않습니다. "
            "컬럼 제거 및 참조 의존성을 포함한 영향 범위를 검토한 뒤 "
            "승인 체크박스를 선택하세요."
        )

        return msg, plan, preview, state, None, False, None, ""

    except Exception as e:

        return (
            f"⑤ 수정계획 연결 실패: {type(e).__name__}: {e}",
            None, pd.DataFrame(), None, None, False, None, ""
        )


def dg_apply_with_approval(
    plan_state,
    reviewed_plan,
    approval_mode,
    folder,
    destination,
    approved,
    report,
):

    """일괄 승인 또는 개별 승인 후 기존 수정 엔진을 호출."""

    from dataguard_full_dataset import (
        prepare_approved_plan,
        sha256,
    )

    import tempfile

    try:

        if not approved:
            raise ValueError("실제 수정 승인 체크박스를 선택하세요.")

        if not plan_state:
            raise ValueError("먼저 수정계획을 생성하세요.")

        if not report or not folder or not destination:
            raise ValueError("보고서, 원본 폴더, 저장 폴더를 지정하세요.")

        if sha256(report) != plan_state["report_sha256"]:
            raise ValueError(
                "보완결과서 변경 감지: 수정계획을 다시 생성하세요."
            )

        if str(Path(folder).resolve()) != plan_state["source"]:
            raise ValueError(
                "원본 폴더 변경 감지: 수정계획을 다시 생성하세요."
            )

        with tempfile.TemporaryDirectory(
            prefix="dg_v13_approval_"
        ) as temp:

            prepared = prepare_approved_plan(
                generated_plan=plan_state["path"],
                reviewed_plan=reviewed_plan,
                approval_mode=approval_mode,
                authorized=approved,
                output_dir=temp,
                expected_sha256=plan_state["plan_sha256"],
            )

            result = dg_apply_report_plan(
                prepared["path"],
                folder,
                destination,
                approved,
                report,
            )

        msg, csv_path, state, output_folder, preview = result

        if state:

            audit = prepared["audit"]

            msg = (
                f'**승인 방식:** '
                f'{"일괄 승인" if approval_mode == "all" else "개별 승인"}'
                f' · 승인 작업 {audit["approved_operations"]:,}건'
                f' · 제외 작업 {audit["excluded_operations"]:,}건\n\n'
                + msg
            )

        # 실행 후 재승인이 필요하도록 체크박스 해제
        return msg, csv_path, state, output_folder, preview, False

    except Exception as e:

        return (
            f"⑤ 수정 중단: {type(e).__name__}: {e}",
            "",
            None,
            "",
            pd.DataFrame(columns=["생성된 수정본 파일"]),
            False,
        )


def dg_clear_generated_plan():

    """보고서/원본 폴더 변경 시 이전 승인 상태 초기화."""

    return (
        None,
        None,
        pd.DataFrame(),
        None,
        False,
        None,
        "",
        "입력 변경 감지: 수정계획을 다시 생성하세요.",
    )


def dg_apply_report_plan(plan,folder,destination,approved,report):
    """Return a readable result folder and created file list, not a Gradio file transfer.

    The CSV log is retained as an ordinary path/state for step ⑥; returning a
    Desktop path to gr.File would otherwise raise Gradio's cache access error.
    """
    if not plan or not folder or not destination:
        return ('수정계획 CSV, 원본 폴더, 수정본 저장 기준 폴더를 모두 지정하세요.',
                '', None, '', pd.DataFrame(columns=['생성된 수정본 파일']))
    try:
        from csv_row_mapping import resolve_mode
        is_csv = bool(report and resolve_mode(report) == 'csv_row')
        if is_csv:
            from dataguard_csv_report_editor import apply_plan
        else:
            from dataguard_report_data_editor import apply_plan
        r = apply_plan(plan, folder, destination, approved, report_file=report)
        c = r['counts']
        created = r.get('created_files', [])
        count = len(created)
        folder_path = str(r['output_dir'])

        msg = (
            f'**⑤ 전체 보완 데이터셋 생성 완료**  \\n'
            f'원본 전체 파일: {c["원본 전체 파일"]:,}개  \\n'
            f'보완 전체 파일: {c["보완 전체 파일"]:,}개  \\n'
            f'실제 수정 파일: {c["실제 수정 파일"]:,}개  \\n'
            f'원본 복사 파일: {c["원본 복사 파일"]:,}개  \\n'
            f'수정·재검증 완료: {c["실제 수정·재검증 완료"]:,}건  \\n'
            f'보류: {c["수정 보류"]:,}건  \\n'
            f'**저장 폴더:** `{folder_path}`  \\n'
            '원본 보존 및 전체 파일 수·무결성 확인.'
        )

        msg += f'\n\n파일 제외·재검증 완료: {c.get("파일 제외·재검증 완료",0):,}건 · 제외 파일: {c.get("제외 파일",0):,}개'
        msg += f'\n기존 보완값·재검증 완료: {c.get("기존 보완값·재검증 완료",0):,}건'
        if c["실제 수정 파일"] == 0 and not c.get("파일 제외·재검증 완료",0) and not c.get("기존 보완값·재검증 완료",0):
            msg += (
                '\\n\\n⚠️ 전체 파일은 생성됐지만 실제 수정 파일은 0개입니다. '
                '승인 상태와 수정 보류 항목을 확인하세요.'
            )

        preview = pd.DataFrame({'생성된 수정본 파일': created[:200]})
        return msg, str(r['csv']), str(r['csv']), folder_path, preview
    except Exception as e:
        return (f'⑤ 수정 중단: {type(e).__name__}: {e}', '', None, '',
                pd.DataFrame(columns=['생성된 수정본 파일']))


def dg_open_corrected_folder(folder_path):
    """Only open the previously returned correction folder on the local Windows PC."""
    path = Path(str(folder_path or '')).expanduser()
    if not path.is_dir() or path.name != '2.라벨링데이터_1차':
        return '저장 폴더가 아직 생성되지 않았습니다. 먼저 수정본 생성 버튼을 실행하세요.'
    if sys.platform != 'win32':
        return f'Windows 파일 탐색기에서 다음 경로를 직접 여세요: `{path}`'
    try:
        os.startfile(str(path))
        return f'파일 탐색기에서 수정본 폴더를 열었습니다: `{path}`'
    except OSError as e:
        return f'폴더 열기 실패: {e}. 경로를 복사하여 직접 열어 주세요.'


def dg_finalize_from_report(report,verified,destination):
    if not report or not verified:return '④ 보완결과서와 ⑤ 재검증 CSV를 지정하세요.',None
    try:
        from csv_row_mapping import resolve_mode
        from dataguard_report_data_editor import _project_id, _read_csv, _project_output_root
        if resolve_mode(report) == 'csv_row':
            from dataguard_csv_report_editor import finalize_excel
            project = _project_id(report, [])
        else:
            from dataguard_report_data_editor import finalize_excel
            project = _project_id(report, _read_csv(verified))
        from dataguard_full_dataset import verify_run
        run_dir = verify_run(report, verified)
        r=finalize_excel(report, verified, run_dir)
        import shutil
        import tempfile
        from uuid import uuid4
        # V1.4: 임시 ID는 파일명이 아니라 폴더명에 적용
        export_root = (
            Path(tempfile.gettempdir())
            / 'dataguard_report_exports'
            / uuid4().hex
        )
        export_root.mkdir(parents=True,exist_ok=False)
        served = export_root / Path(r['path']).name
        shutil.copy2(r['path'],served)
        return (f'**⑥ 최종 Excel 생성 완료** · 재검증 완료 {r["completed"]:,}건만 반영했습니다. '
                '기존 보고서와 구문 규칙은 보존했습니다.'),str(served)
    except Exception as e:
        return f'⑥ 최종 Excel 생성 실패: {type(e).__name__}: {e}',None


CSS = """
.gradio-container {max-width: 1560px !important; margin: auto !important;}
#title {margin-bottom: 3px;}
footer {display: none !important;}
/* Six workflow tabs on one line, with horizontal scrolling on narrow screens. */
#workflow-tabs .tab-nav,
#workflow-tabs [role="tablist"] {
    display: flex !important;
    flex-direction: row !important;
    flex-wrap: nowrap !important;
    white-space: nowrap !important;
    overflow-x: auto !important;
    overflow-y: hidden !important;
    scrollbar-width: thin;
    width: 100% !important;
    gap: 2px !important;
}
#workflow-tabs .tab-nav button,
#workflow-tabs [role="tablist"] button[role="tab"] {
    flex: 0 0 auto !important;
    min-width: 0 !important;
    white-space: nowrap !important;
    word-break: keep-all !important;
    padding: 9px 10px !important;
    font-size: 13px !important;
}
"""


def build_app():
    with gr.Blocks(title='DataGuard Agent | 규칙 사전') as demo:
        gr.Markdown('# DataGuard Agent', elem_id='title')
        gr.Markdown('검사결과서 등록 · 규칙 승인 · 보완결과서 생성 · ChatGPT 맞춤 스크립트 · 실제 데이터 연결 및 수정 · 보완 전후 Excel 최종 반영')
        workspace = gr.Radio(choices=WORKSPACES, value='new',
                             label='작업할 지식 사전')
        with gr.Tabs(elem_id="workflow-tabs"):
            with gr.Tab('① 검사결과서 등록'):
                gr.Markdown('검사결과서(.xlsx)를 올리고 **사업 추가**를 누르세요.')
                uploads = gr.File(label='검사결과서 업로드', file_count='multiple',
                                  file_types=['.xlsx'], type='filepath')
                identified = gr.Markdown('')
                override = gr.Textbox(label='사업 ID (자동 인식되지 않을 때만 입력)',
                                      placeholder='예: 99', max_lines=1, visible=False)
                with gr.Row():
                    add_button = gr.Button('사업 추가 / 규칙 갱신', variant='primary')
                    refresh_button = gr.Button('현재 사전 새로고침')
                register_msg = gr.Markdown('')
                summary = gr.Markdown('현재 사전 상태를 불러오는 중')
                conflicts = gr.Dataframe(label='구축기업 ↔ 검사 규칙 불일치',
                    value=pd.DataFrame(columns=VIEW_COLS), interactive=False, wrap=True)

            with gr.Tab('② 규칙 승인'):
                gr.Markdown('불일치 규칙만 검토해. **검사 규칙과 구축기업 규칙 중 하나를 선택**하면 '
                            '원본과 별도의 승인 이력으로 저장돼.  '
                            '현재 자동 활성화 지원 범위는 **정규식(pattern) 충돌**이야.')
                selector = gr.Dropdown(label='불일치 규칙 선택', choices=[], interactive=True)
                info = gr.Markdown('불일치 규칙을 선택해 주세요.')
                with gr.Row():
                    company = gr.Textbox(label='구축기업 구문규칙', interactive=False, lines=2)
                    inspection = gr.Textbox(label='검사 구문규칙', interactive=False, lines=2)
                status = gr.Textbox(label='현재 승인 상태', interactive=False)
                source = gr.Radio(choices=[('검사 구문규칙', 'inspection'),
                                           ('구축기업 구문규칙', 'company')],
                                  value='inspection', label='승인할 출처')
                reviewer = gr.Textbox(label='검토자', placeholder='승인 이력에 기록할 이름')
                reason = gr.Textbox(label='결정 근거 / 철회 사유', lines=2,
                                    placeholder='예: 원본 데이터 파일명은 숫자 5자리 + .jpg 형식임을 확인')
                ack = gr.Checkbox(label='원본 검사결과서의 두 규칙을 직접 확인했습니다.')
                with gr.Row():
                    approve_button = gr.Button('선택한 규칙 승인', variant='primary')
                    revoke_button = gr.Button('기존 승인 철회')
                outcome = gr.Markdown('')
                gr.Markdown('**주의:** 승인 화면은 로컬 PoC이며 사용자 인증·권한 관리 기능은 없어. '
                            '승인 이력은 `rule_approvals.json`, `rule_approval_history.jsonl`에 기록돼. '
                            '새 검사결과서로 규칙 원문이 달라지면 과거 승인값은 적용하지 않아.')

            with gr.Tab('③ 보완결과서 생성'):
                report_input = gr.File(label='검사결과서 Excel', file_count='single',
                                       file_types=['.xlsx'], type='filepath')
                report_round = gr.Number(label='보완 차수', value=1, precision=0, minimum=1, maximum=99)
                gr.Markdown('검사결과서만으로 보완결과서 초안을 생성합니다. ④ ChatGPT 맞춤 스크립트 작성 후 ⑤에서 실제 데이터 연결 및 수정을 진행하고 ⑥에서 보완 전후 Excel 최종 반영을 수행합니다.')
                make_report = gr.Button('보완결과서 초안 생성', variant='primary')
                report_notice = gr.Markdown('')
                report_download = gr.File(label='보완결과서 다운로드', interactive=False)
                gr.Markdown('원본 라벨링데이터가 없는 경우 실제 보완 완료 건수는 0건으로 작성됩니다.')

            with gr.Tab('④ ChatGPT 맞춤 스크립트'):
                from chatgpt_script_bridge import build_script_help_tab
                folder_shared = gr.Textbox(visible=False, value='')
                empty_review = gr.State(None)
                empty_agent = gr.State(None)
                empty_generated = gr.State(None)
                excel_result_state = gr.State(None)
                chatgpt_completed_state = gr.State(None)
                build_script_help_tab(report_input, report_download, folder_shared, choose_local_folder,
                                      matcher_inspection=report_input, review_csv=empty_review,
                                      agent_csv=empty_agent, generated_csv=empty_generated,
                                      step5_output=excel_result_state,
                                      completed_report_state=chatgpt_completed_state)

            with gr.Tab('⑤ 실제 데이터 연결 및 수정'):
                gr.Markdown('④에서 생성한 **보완결과서의 보완 후 상태**를 기준으로 실제 데이터를 대조합니다. '
                            '007은 CSV 행/헤더, 그 외는 기존 JSON 방식으로 처리합니다. '
                            'CSV는 전체 일괄 승인 또는 개별 승인을 지원합니다. 정상 및 보류 데이터도 포함하여 전체 보완 데이터셋을 생성하고 모든 파일명에 `_1차`를 붙입니다.')
                report_for_edit=gr.File(label='④에서 생성한 보완결과서 Excel',file_types=['.xlsx'],type='filepath')
                load_completed=gr.Button('④ 보완결과서 불러오기',variant='secondary')
                load_completed_notice=gr.Markdown('')
                with gr.Row():
                    source_dir=gr.Textbox(label='실제 라벨링 데이터 폴더 (원본)',
                        placeholder=r'C:\...\2.라벨링데이터',scale=5)
                    folder_browse=gr.Button('📁 원본 폴더 선택',scale=1)
                browse_notice=gr.Markdown('')
                destination_dir=gr.Textbox(label='수정본 저장 기준 폴더 (기본값: Windows 바탕화면)',
                    value=str(Path.home() / 'Desktop'),
                    info='자동 저장: 바탕화면/보완_1차/보완_1차/2.라벨링데이터_1차 (원본과 별도, 파일명 _1차.json 또는 _1차.csv)')
                exclude_missing=gr.Checkbox(
                    label="최종 보완 폴더임을 확인했으며, 삭제·제외 제안 파일의 미존재를 제외 보완 후보로 인정합니다 (JSON 전용)",
                    value=False,
                    interactive=False
                )
                plan_button=gr.Button('보완결과서 내용과 실제 데이터 대조 · 수정계획 생성',variant='primary')
                plan_notice=gr.Markdown('')
                plan_csv=gr.File(label='생성된 수정계획 CSV (일괄 승인 시 재업로드 불필요)',interactive=False)
                plan_preview=gr.Dataframe(label='수정계획 미리보기 (CSV 최대 200건 / JSON 최대 40건)',interactive=False)
                generated_plan_state = gr.State(None)

                approval_mode = gr.Radio(
                    choices=[
                        ('검증된 수정 후보 전체 일괄 승인', 'all'),
                        ('CSV를 통한 개별 승인', 'manual'),
                    ],
                    value='all',
                    label='수정계획 승인 방식',
                )

                gr.Markdown(
                    '전체 일괄 승인 시 수정계획을 다시 업로드할 필요가 없습니다. '
                    '제외할 작업이 있을 때만 N 표시한 CSV를 업로드하세요. '
                    '개별 승인 방식에서는 Y로 승인한 CSV 업로드가 필요합니다.'
                )

                approved_plan = gr.File(
                    label='검토한 수정계획 CSV (일괄 승인 시 선택사항)',
                    file_types=['.csv'],
                    type='filepath',
                )
                apply_approval = gr.Checkbox(
                    label=(
                        '수정계획 전체와 컬럼 제거 등 영향 범위를 확인했으며 '
                        '선택한 승인 방식에 따른 실제 데이터 수정 및 파일 제외 확인을 승인합니다.'
                    ),
                    value=False,
                )
                apply_button=gr.Button('승인된 오류 실제 수정 · 전체 보완 데이터셋 생성 · 재검증',variant='primary')
                apply_notice=gr.Markdown('')
                gr.Markdown('### 생성된 보완_1차 수정본 확인')
                corrected_folder=gr.Textbox(label='실제 수정본 저장 폴더 (복사하여 Windows 탐색기에서 열기)',
                    interactive=False,buttons=['copy'],placeholder='수정 후 저장 폴더가 표시됩니다.')
                corrected_files=gr.Dataframe(label='전체 보완 데이터셋 파일 목록 (최대 200개)',
                    interactive=False)
                open_folder_btn=gr.Button('📂 수정본 저장 폴더 열기 (현재 PC)',variant='secondary')
                open_folder_notice=gr.Markdown('')
                verified_csv=gr.Textbox(label='수정 결과 기록 CSV 경로 (⑥ 반영용, 직접 확인 가능)',interactive=False,buttons=['copy'])
                verified_state=gr.State(None)
                gr.Markdown('**주의:** CSV 컬럼 제거는 전체 데이터 행에 영향을 주므로 식별자·참조 의존성을 검토한 뒤 승인하세요. '
                            '셀 수정은 구문규칙 및 명시적 목표값을 확인할 수 있을 때만 지원합니다. '
                            '원본/기존 수정본 덮어쓰기 금지. 수정값 불명확 항목은 일괄 승인 대상에서 제외합니다.')

            with gr.Tab('⑥ 보완 전후 Excel 최종 반영'):
                gr.Markdown('⑤에서 실제 수정 및 재검증한 건만 ④ 보완결과서에 완료 상태로 기록합니다. '
                            '원본 보고서는 보존하고 최종본을 별도로 저장합니다.')
                import_button=gr.Button('④ 보완결과서 및 ⑤ 검증결과 불러오기',variant='secondary')
                final_report=gr.File(label='④ 보완결과서 Excel',file_types=['.xlsx'],type='filepath')
                final_verified=gr.Textbox(label='⑤ 수정·재검증 결과 CSV 경로',buttons=['copy'])
                import_notice=gr.Markdown('')
                excel_button=gr.Button('재검증 완료 건만 최종 Excel 반영',variant='primary')
                excel_notice=gr.Markdown('')
                excel_download=gr.File(label='최종 보완결과서 Excel',interactive=False)

        # ④ 실행 완료 Excel을 State로 전달하며, ③ 초안만 있을 경우 사용자에게 안내.
        load_completed.click(
            lambda completed:(gr.update(value=completed if completed else None),
                '④ 실행 완료 보완결과서를 불러왔습니다.' if completed else
                '④ 실행 완료 파일이 없습니다. ④에서 스크립트를 실행하거나 보완결과서 Excel을 직접 선택하세요.'),
            [chatgpt_completed_state],[report_for_edit,load_completed_notice])
        folder_browse.click(choose_local_folder,[source_dir],[source_dir,browse_notice],concurrency_limit=1)
        source_dir.change(lambda x:x,[source_dir],[folder_shared])
        plan_button.click(
            dg_prepare_approval,
            [report_for_edit, source_dir, exclude_missing],
            [
                plan_notice, plan_csv, plan_preview,
                generated_plan_state, approved_plan,
                apply_approval, verified_state, verified_csv,
            ],
            concurrency_limit=1,
            concurrency_id='dg_stage5',
        )

        reset_outputs = [
            generated_plan_state, plan_csv, plan_preview,
            approved_plan, apply_approval,
            verified_state, verified_csv, plan_notice,
        ]

        report_for_edit.change(
            dg_report_changed,
            inputs=[report_for_edit],
            outputs=[*reset_outputs, exclude_missing],
        )

        source_dir.change(
            dg_clear_generated_plan,
            inputs=None,
            outputs=reset_outputs,
        )

        exclude_missing.change(dg_clear_generated_plan, inputs=None, outputs=reset_outputs)

        approval_mode.change(
            lambda: False,
            inputs=None,
            outputs=[apply_approval],
        )

        approved_plan.change(
            lambda: False,
            inputs=None,
            outputs=[apply_approval],
        )

        destination_dir.change(
            lambda: False,
            inputs=None,
            outputs=[apply_approval],
        )
        apply_button.click(
            dg_apply_with_approval,
            [
                generated_plan_state,
                approved_plan,
                approval_mode,
                source_dir,
                destination_dir,
                apply_approval,
                report_for_edit,
            ],
            [
                apply_notice,
                verified_csv,
                verified_state,
                corrected_folder,
                corrected_files,
                apply_approval,
            ],
            concurrency_limit=1,
            concurrency_id='dg_stage5',
        )
        open_folder_btn.click(dg_open_corrected_folder,[corrected_folder],[open_folder_notice])
        import_button.click(
            lambda completed,chosen,verification:(
                gr.update(value=chosen or completed),gr.update(value=verification),
                '④ 보완결과서와 ⑤ 검증결과를 불러왔습니다.' if (chosen or completed) and verification else
                '④ 보완결과서 또는 ⑤ 검증결과가 없습니다.'),
            [chatgpt_completed_state,report_for_edit,verified_state],
            [final_report,final_verified,import_notice])
        excel_button.click(dg_finalize_from_report,
            [final_report,final_verified,destination_dir],
            [excel_notice,excel_download],concurrency_limit=1)

        uploads.change(on_uploaded_files, [uploads, workspace], [override, identified])
        workspace.change(on_uploaded_files, [uploads, workspace], [override, identified])
        add_button.click(register_workbooks, [uploads, workspace, override],
                         [summary, conflicts, selector, register_msg, uploads, override], concurrency_limit=1)
        refresh_button.click(refresh, inputs=[workspace], outputs=[summary, conflicts, selector])
        workspace.change(refresh, inputs=[workspace], outputs=[summary, conflicts, selector])
        selector.change(conflict_detail, [selector, workspace],
                        [company, inspection, status, info])
        approve_button.click(lambda k, s, r, n, a, w: change_decision(k, s, r, n, a, 'approve', w),
                             [selector, source, reviewer, reason, ack, workspace],
                             [summary, conflicts, selector, outcome], concurrency_limit=1)
        revoke_button.click(lambda k, s, r, n, a, w: change_decision(k, s, r, n, a, 'revoke', w),
                            [selector, source, reviewer, reason, ack, workspace],
                            [summary, conflicts, selector, outcome], concurrency_limit=1)
        make_report.click(create_report,
                          [report_input, report_round],
                          [report_notice, report_download], concurrency_limit=1)
        demo.load(refresh, inputs=[workspace], outputs=[summary, conflicts, selector])
    return demo


if __name__ == '__main__':
    build_app().launch(server_name='127.0.0.1', share=False, inbrowser=True,
                       show_error=True, footer_links=[], css=CSS)
