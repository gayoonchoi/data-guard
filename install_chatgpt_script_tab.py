"""DataGuard 기존 Gradio ①~⑤ 화면에 ⑥ ChatGPT 코드 도우미 탭 추가.

이 파일은 DataGuard 루트에 chatgpt_script_bridge.py와 함께 놓고 실행하세요.
기존 Gradio 파일의 고정 앵커에만 새 탭을 추가하고 백업합니다.
"""
from __future__ import annotations
import ast
from datetime import datetime
from pathlib import Path
import shutil
import sys

ROOT = Path(__file__).resolve().parent
UI = ROOT / 'dataguard_gradio_ui.py'
MODULE = ROOT / 'chatgpt_script_bridge.py'
ANCHOR = '        agent_use_step4.click('
TAG = "with gr.Tab('⑥ ChatGPT 맞춤 스크립트')"
SNIPPET = """        with gr.Tab('⑥ ChatGPT 맞춤 스크립트'):
            from chatgpt_script_bridge import build_script_help_tab
            build_script_help_tab(report_input, report_download, matcher_folder, choose_local_folder)

"""
IGNORE_APPEND = '''\n# ChatGPT code-helper: local script runs & internal paths\nlocal_runs/\n.dataguard_backups/\n'''


def main():
    if not UI.is_file():
        print('[중단] 프로젝트 루트에서 실행해야 합니다. dataguard_gradio_ui.py를 찾지 못했습니다.')
        return 2
    if not MODULE.is_file():
        print('[중단] chatgpt_script_bridge.py가 없습니다. 패키지 전체를 같은 폴더에 압축 해제해 주세요.')
        return 2
    try:
        content = UI.read_text(encoding='utf-8')
        ast.parse(content, filename=str(UI))
        ast.parse(MODULE.read_text(encoding='utf-8'), filename=str(MODULE))
    except (SyntaxError, UnicodeError) as e:
        print(f'[중단] 기존 Python 코드 문법/인코딩 오류: {e}')
        return 2
    if TAG in content:
        print('[설치됨] ⑥ ChatGPT 맞춤 스크립트 탭이 이미 있습니다. 변경하지 않았습니다.')
        return 0
    if content.count(ANCHOR) != 1 or "with gr.Tab('⑤ 보완 전후 Excel 반영')" not in content:
        print('[중단] 현재 Gradio 코드 구조가 지원 대상과 다릅니다. 강제로 덮어쓰지 않았습니다.')
        return 2
    updated = content.replace(ANCHOR, SNIPPET + ANCHOR, 1)
    try:
        ast.parse(updated, filename=str(UI))
    except SyntaxError as e:
        print(f'[중단] 수정 후 문법 오류: {e}')
        return 2
    backup_dir = ROOT / '.dataguard_backups' / ('chatgpt_tab_' + datetime.now().strftime('%Y%m%d_%H%M%S'))
    backup_dir.mkdir(parents=True, exist_ok=True)
    shutil.copy2(UI, backup_dir / 'dataguard_gradio_ui.py')
    UI.write_text(updated, encoding='utf-8')
    ignore = ROOT / '.gitignore'
    prior = ignore.read_text(encoding='utf-8') if ignore.exists() else ''
    if 'local_runs/' not in prior or '.dataguard_backups/' not in prior:
        shutil.copy2(ignore, backup_dir / '.gitignore') if ignore.is_file() else None
        with ignore.open('a', encoding='utf-8') as f:
            f.write(IGNORE_APPEND)
    print('[설치 성공] ⑥ ChatGPT 맞춤 스크립트 탭 추가 완료')
    print('[백업 위치]', backup_dir)
    print('[안내] 실행 중인 Gradio를 중단하고 다시 시작하세요: python dataguard_gradio_ui.py')
    return 0


if __name__ == '__main__':
    sys.exit(main())
