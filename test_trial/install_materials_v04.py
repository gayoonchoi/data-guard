# -*- coding: utf-8 -*-
"""DataGuard ⑥ 패치 — 실행 시 프로젝트 소스 백업 후 파일 복사."""
import ast
from datetime import datetime
from pathlib import Path
import shutil
import sys

HERE = Path(__file__).resolve().parent
PATCH = HERE / 'patch'
SOURCES = [
    Path('chatgpt_material_collector.py'),
    Path('chatgpt_draft_reconciler.py'),
    Path('chatgpt_script_bridge.py'),
    Path('5. ExcelReport') / 'template_style_engine.py',
]

def target_root():
    if len(sys.argv) > 1:
        target = Path(sys.argv[1].strip('"')).expanduser()
    elif (HERE/'dataguard_gradio_ui.py').is_file():
        target = HERE
    else:
        try:
            import tkinter as tk
            from tkinter import filedialog
            root = tk.Tk(); root.withdraw(); root.attributes('-topmost', True)
            chosen = filedialog.askdirectory(title='data-guard-agent 프로젝트 폴더를 선택해 주세요')
            root.destroy()
            if not chosen: raise SystemExit('프로젝트 폴더 선택을 취소했습니다.')
            target=Path(chosen)
        except ImportError:
            raise SystemExit('프로젝트 폴더를 인자로 지정하세요. python install_materials_v04.py "C:\\...\\data-guard-agent"')
    if not (target/'dataguard_gradio_ui.py').is_file() or not (target/'chatgpt_script_bridge.py').is_file():
        raise SystemExit(f'올바른 DataGuard 프로젝트 폴더가 아닙니다: {target}')
    return target

def main():
    root = target_root()
    for part in SOURCES:
        src = PATCH/part
        if not src.is_file(): raise SystemExit(f'패치 파일이 없습니다: {src}')
        ast.parse(src.read_text(encoding='utf-8-sig'))
    backup = root/'.dataguard_backups'/('materials_v04_'+datetime.now().strftime('%Y%m%d_%H%M%S'))
    for part in SOURCES:
        current=root/part
        if current.exists():
            dst=backup/part
            dst.parent.mkdir(parents=True,exist_ok=True)
            shutil.copy2(current,dst)
    for part in SOURCES:
        dest=root/part
        dest.parent.mkdir(parents=True,exist_ok=True)
        shutil.copy2(PATCH/part,dest)
    try:
        import artifact_tool  # noqa
        dependency = '확인됨'
    except ImportError:
        dependency = '설치되지 않음 - 보완결과서 자동 기록 기능에는 artifact_tool 필요'
    print('')
    print('[설치 성공] DataGuard ⑥ 최종 보완 폴더 기준 자료수집 + 미발견 상태 반영 (v04)')
    print('프로젝트:',root)
    print('원본 코드 백업:',backup)
    print('artifact_tool:',dependency)
    print('Gradio를 Ctrl+C로 중지하고 python dataguard_gradio_ui.py로 다시 시작하세요.')

if __name__ == '__main__':
    main()
