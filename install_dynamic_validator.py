"""Non-destructive, version-tolerant installation into existing DataGuard Agent."""
from __future__ import annotations

import ast
from datetime import datetime
from pathlib import Path
import shutil
import sys

MARK = 'DYNAMIC_CODEGEN_v01'
BASE = Path(__file__).resolve().parent
SRC = BASE / 'patch_files' / 'dynamic_validator_codegen.py'
ROOT = Path.cwd()
UI = ROOT / 'dataguard_gradio_ui.py'
DST = ROOT / '1. RuleEngine' / 'dynamic_validator_codegen.py'

HELPER = '''\n# DYNAMIC_CODEGEN_v01 — local, inspection-specific code generator; never executes model Python.\ndef generate_dynamic_validator_from_step4(evidence_path, model, include_before):\n    if not evidence_path:\n        return '먼저 ④ 실제 데이터 검증 CSV를 생성해 주세요.', None, None\n    try:\n        root = Path(__file__).resolve().parent\n        path = root / '1. RuleEngine' / 'dynamic_validator_codegen.py'\n        spec = importlib.util.spec_from_file_location('dg_dynamic_codegen_v01', path)\n        mod = importlib.util.module_from_spec(spec)\n        spec.loader.exec_module(mod)\n        result = mod.generate(\n            evidence_path, out_dir=root / '1. RuleEngine' / 'outputs' / 'generated_validators',\n            model=str(model or 'qwen2.5:7b-instruct').strip(),\n            include_before=bool(include_before),\n        )\n        if not result.get('script'):\n            return ('⚠️ 생성 안 됨: ' + result.get('notice', '') + '\\n\\n④ CSV의 파일 연결/실제값/검사 규칙을 확인하세요.'), None, None\n        text = ('**동적 Python 생성 성공** — ' + result['notice'] + '\\n\\n'\n                + '**중요:** 수정안은 Ollama 제안이며 실제 수정 완료가 아닙니다. '\n                + 'Python 파일은 검토용/재실행용입니다. ⑤에는 생성된 검토 CSV를 사용하세요.')\n        return text, result['script'], result['csv']\n    except Exception as exc:\n        return '동적 코드 생성 실패: ' + type(exc).__name__ + ': ' + str(exc), None, None\n\n\ndef load_step5_with_codegen(report_inspection, report_output, matcher_inspection, review_csv,\n                            ollama_csv=None, generated_csv=None):\n    chosen = generated_csv if generated_csv and (_model_csv_count(generated_csv) or 0) > 0 else ollama_csv\n    return load_step5_inputs(report_inspection, report_output, matcher_inspection,\n                             review_csv, chosen)\n\n'''

BUTTONS = '''\n            # DYNAMIC_CODEGEN_v01 — this is independent of the existing Correction Agent button.\n            gr.Markdown('### ④-C 검증 결과 기반 전용 Python 즉시 생성 (실험)')\n            gr.Markdown('④의 실제값·검사 규칙으로 **로컬 Ollama가 수정 제안을 작성**하고, '\n                        '안전한 Python 템플릿에 저장합니다. 원본 데이터는 변경하지 않습니다.')\n            dynamic_codegen_button = gr.Button('④ 검토 결과 → Python 코드·⑤ CSV 생성', variant='secondary')\n            dynamic_codegen_notice = gr.Markdown('')\n            with gr.Row():\n                dynamic_generated_py = gr.File(label='생성된 전용 Python 코드 (검토·재실행용)', interactive=False)\n                dynamic_generated_csv = gr.File(label='수정 제안 검토 CSV (⑤ 반영용)', interactive=False)\n\n'''

BINDING = '''        # DYNAMIC_CODEGEN_v01 — use the same Step 4 review CSV, never the original data.\n        dynamic_codegen_button.click(\n            generate_dynamic_validator_from_step4,\n            inputs=[evidence_csv, agent_model, agent_include_before],\n            outputs=[dynamic_codegen_notice, dynamic_generated_py, dynamic_generated_csv],\n            concurrency_limit=1,\n        )\n'''


def main():
    if not UI.is_file():
        raise SystemExit('[중단] dataguard_gradio_ui.py가 있는 프로젝트 최상위에서 실행하세요.')
    if not SRC.is_file():
        raise SystemExit('[중단] ZIP 안의 patch_files 폴더가 없습니다. 전체를 압축 해제하세요.')
    source = UI.read_text(encoding='utf-8-sig')
    if MARK in source:
        print('[이미 설치됨] UI에서 생성 기능이 발견됩니다. 코드를 덮어쓰지 않았습니다.')
        return
    anchors = [
        ('\nCSS = """', HELPER + '\nCSS = """'),
        ("        with gr.Tab('⑤ 보완 전후 Excel 반영'):", BUTTONS + "        with gr.Tab('⑤ 보완 전후 Excel 반영'):"),
        ('        agent_use_step4.click(', BINDING + '\n        agent_use_step4.click('),
        ('            load_step5_inputs,\n', '            load_step5_with_codegen,\n'),
        ('inputs=[report_input, report_download, matcher_inspection, evidence_csv, agent_csv],',
         'inputs=[report_input, report_download, matcher_inspection, evidence_csv, agent_csv, dynamic_generated_csv],'),
    ]
    for old, new in anchors:
        n = source.count(old)
        if n != 1:
            raise SystemExit(f'[중단] UI 구조가 예상과 달라 설치하지 않습니다. 단서: {old[:70]!r}, 일치 {n}회')
        source = source.replace(old, new, 1)
    ast.parse(source)
    ast.parse(SRC.read_text(encoding='utf-8'))
    backup = ROOT.parent / (ROOT.name + '_backup_codegen_' + datetime.now().strftime('%Y%m%d_%H%M%S'))
    backup.mkdir(parents=True, exist_ok=False)
    shutil.copy2(UI, backup / UI.name)
    if DST.is_file():
        shutil.copy2(DST, backup / DST.name)
    DST.parent.mkdir(parents=True, exist_ok=True)
    tmp = UI.with_suffix('.py.new')
    try:
        tmp.write_text(source, encoding='utf-8')
        shutil.copy2(SRC, DST)
        tmp.replace(UI)
    except Exception:
        tmp.unlink(missing_ok=True)
        shutil.copy2(backup / UI.name, UI)
        raise
    print('[설치 완료] ④-C Python 코드 즉시 생성 버튼 추가')
    print('[백업 폴더]', backup)
    print('[실행] python dataguard_gradio_ui.py')

if __name__ == '__main__':
    main()
