
from pathlib import Path
import ast

src = Path(
    input("기존 dataguard_gradio_ui_v3.py 전체 경로: ")
    .strip().strip('"')
)

code = src.read_text(encoding="utf-8-sig")


def replace_once(old, new):
    global code

    if code.count(old) != 1:
        raise ValueError(
            f"수정 대상 코드 확인 필요:\n{old}"
        )

    code = code.replace(old, new, 1)


# 1. 보고서별 파일 제외 정책 자동 판별 함수 추가
replace_once(
    "def dg_prepare_from_report(report,folder,exclude_missing=False):",
    '''def dg_exclusion_policy_update(report):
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


def dg_prepare_from_report(report,folder,exclude_missing=False):'''
)


# 2. CSV 사업에서 예외 발생 대신 제외 정책 자동 해제
replace_once(
    "        if is_csv and exclude_missing: raise ValueError('CSV 행 식별자 사업은 파일 제외 정책을 지원하지 않습니다.')",
    '''        # CSV 행 식별자는 개별 파일 제외 대상이 아니다.
        # 이전 JSON 사업의 체크박스 상태가 남아 있어도
        # CSV 사업에서는 파일 제외 정책을 적용하지 않는다.
        if is_csv:
            exclude_missing = False'''
)


# 3. 초기 파일 제외 체크박스 비활성화
replace_once(
    'exclude_missing=gr.Checkbox(label="최종 보완 폴더임을 확인했으며, 삭제·제외 제안 파일의 미존재를 제외 보완 후보로 인정합니다 (JSON 전용)",value=False)',
    '''exclude_missing=gr.Checkbox(
                    label="최종 보완 폴더임을 확인했으며, 삭제·제외 제안 파일의 미존재를 제외 보완 후보로 인정합니다 (JSON 전용)",
                    value=False,
                    interactive=False
                )'''
)


# 4. 보완결과서 변경 이벤트 수정
replace_once(
    '''        report_for_edit.change(
            dg_clear_generated_plan,
            inputs=None,
            outputs=reset_outputs,
        )''',
    '''        report_for_edit.change(
            dg_report_changed,
            inputs=[report_for_edit],
            outputs=[*reset_outputs, exclude_missing],
        )'''
)


# 5. Python 문법 검사
ast.parse(code)


# 6. 원본과 별도 폴더에 수정본 저장
output_dir = src.parent / "DataGuard_수정본"
output_dir.mkdir(parents=True, exist_ok=True)

output = output_dir / "dataguard_gradio_ui_v3.py"

with output.open("x", encoding="utf-8") as f:
    f.write(code)

print("=" * 60)
print("DataGuard UI 수정본 생성 완료")
print("Python 문법 검사 통과")
print("원본 소스코드 유지")
print("저장 경로:", output)
print("=" * 60)
