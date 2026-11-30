# -*- coding: utf-8 -*-
"""DataGuard ⑥ 로컬 자료수집·프롬프트 템플릿 v0.5 설치기.
다른 탭 및 원본 데이터를 변경하지 않으며, 변경하는 Python 소스는 백업합니다.
"""
from __future__ import annotations
import ast
from datetime import datetime
from pathlib import Path
import shutil
import sys

HERE=Path(__file__).resolve().parent
PATCH=HERE/'patch'
FILES=[
    'chatgpt_material_collector.py',
    'chatgpt_draft_reconciler.py',
    'chatgpt_prompt_templates.py',
    'chatgpt_script_bridge.py',
]


def find_project():
    if len(sys.argv)>1:
        root=Path(sys.argv[1].strip('"')).expanduser()
    elif (HERE/'dataguard_gradio_ui.py').is_file():
        root=HERE
    else:
        import tkinter as tk
        from tkinter import filedialog
        app=tk.Tk()
        app.withdraw();app.attributes('-topmost',True)
        try:
            chosen=filedialog.askdirectory(title='data-guard-agent 프로젝트 폴더 선택 (dataguard_gradio_ui.py가 있는 폴더)')
        finally:
            app.destroy()
        if not chosen:
            raise SystemExit('설치 취소: 프로젝트 폴더를 선택하지 않았습니다.')
        root=Path(chosen)
    if not (root/'dataguard_gradio_ui.py').is_file() or not (root/'chatgpt_script_bridge.py').is_file():
        raise SystemExit(f'프로젝트 폴더가 아닙니다: {root}')
    old=(root/'chatgpt_script_bridge.py').read_text(encoding='utf-8-sig')
    if 'build_script_help_tab' not in old:
        raise SystemExit('기존 ⑥ 탭 함수가 없어 설치를 중단합니다. 다른 프로젝트를 선택했는지 확인해 주세요.')
    return root


def main():
    root=find_project()
    for name in FILES:
        source=PATCH/name
        if not source.is_file():
            raise SystemExit('패치 파일 누락: '+str(source))
        ast.parse(source.read_text(encoding='utf-8-sig'),filename=name)
    backup=root/'.dataguard_backups'/('chatgpt_v05_'+datetime.now().strftime('%Y%m%d_%H%M%S_%f'))
    existed=[]
    for name in FILES:
        target=root/name
        if target.exists():
            backup.mkdir(parents=True,exist_ok=True)
            shutil.copy2(target,backup/name)
            existed.append(name)
    completed=[]
    try:
        for name in FILES:
            shutil.copy2(PATCH/name,root/name)
            completed.append(name)
        for name in FILES:
            ast.parse((root/name).read_text(encoding='utf-8-sig'))
    except Exception:
        for name in completed:
            if name in existed:
                shutil.copy2(backup/name,root/name)
            else:
                (root/name).unlink(missing_ok=True)
        raise
    print('')
    print('[설치 완료] ⑥ ChatGPT 자료 수집 + 프롬프트 템플릿 + 사업별 Python 이름 (v0.5)')
    print('프로젝트:',root)
    print('백업:',backup if existed else '기존 파일 없음')
    print('artifact_tool 설치 불필요 (⑥ 자료 수집 경로)')
    print('기존 Gradio를 Ctrl+C로 완전히 종료한 후: python dataguard_gradio_ui.py')


if __name__=='__main__':
    main()
