
# -*- coding: utf-8 -*-
"""
DataGuard Agent V1.2 -> V1.3
수정계획 일괄 승인 및 자동 연결

실행:
    python upgrade_dataguard_v13.py
"""

from pathlib import Path
from datetime import datetime
import shutil

ROOT = Path(__file__).resolve().parent

FILES = [
    "dataguard_gradio_ui_v3.py",
    "dataguard_full_dataset.py",
    "README.md",
]


def replace_once(text, old, new):

    count = text.count(old)

    if count != 1:
        raise RuntimeError(
            f"패치 위치 불일치 ({count}개): {old[:120]}"
        )

    return text.replace(old, new, 1)


# =========================================================
# 1. 전체 데이터셋 엔진에 승인 처리 기능 추가
# =========================================================

APPROVAL_ENGINE = r'''

# =========================================================
# DataGuard V1.3 - 수정계획 일괄 승인
# =========================================================

def prepare_approved_plan(
    generated_plan,
    reviewed_plan,
    approval_mode,
    authorized,
    output_dir,
    expected_sha256,
):
    """
    생성된 수정계획을 기준으로 승인 사본을 생성한다.

    all:
        검증된 수정 후보 전체 승인.
        N으로 표시된 작업은 제외.

    manual:
        Y로 명시한 수정 후보만 승인.

    원본 수정계획 및 라벨링데이터는 변경하지 않는다.
    """

    if not authorized:
        raise ValueError("실제 데이터 수정 승인 체크박스를 선택하세요.")

    if approval_mode not in ("all", "manual"):
        raise ValueError("지원하지 않는 승인 방식입니다.")

    generated_plan = Path(generated_plan).resolve()

    if sha256(generated_plan) != expected_sha256:
        raise ValueError(
            "생성된 수정계획이 변경되었습니다. 다시 생성하세요."
        )

    columns, original = read_csv(generated_plan)

    required = {"현재 상태", "수정 승인"}

    if not columns or not required.issubset(columns):
        raise ValueError("수정계획 필수 컬럼 누락")

    if len(columns) != len(set(columns)):
        raise ValueError("수정계획 중복 컬럼 발견")

    if approval_mode == "manual" and not reviewed_plan:
        raise ValueError("개별 승인한 CSV를 업로드하세요.")

    reviewed_hash = None
    reviewed = original

    if reviewed_plan:

        reviewed_plan = Path(reviewed_plan).resolve()
        reviewed_hash = sha256(reviewed_plan)

        reviewed_columns, reviewed = read_csv(reviewed_plan)

        if (
            reviewed_columns != columns
            or len(reviewed) != len(original)
        ):
            raise ValueError("수정계획 컬럼 또는 행 수 불일치")

        for base, actual in zip(original, reviewed):

            for col in columns:

                if col == "수정 승인":
                    continue

                if base.get(col) != actual.get(col):
                    raise ValueError(
                        "수정 승인 열 외의 내용이 변경되었습니다."
                    )

        if sha256(reviewed_plan) != reviewed_hash:
            raise ValueError("검토 계획을 읽는 중 변경되었습니다.")

    approved_rows = []

    candidate_count = 0
    approved_count = 0
    excluded_count = 0
    held_count = 0

    for base, actual in zip(original, reviewed):

        if (
            set(base) != set(columns)
            or set(actual) != set(columns)
            or any(v is None for v in base.values())
            or any(v is None for v in actual.values())
        ):
            raise ValueError("수정계획 CSV 행 형식 오류")

        row = dict(base)

        candidate = (
            row.get("현재 상태") == "수정 후보 · 승인 대기"
        )

        decision = str(
            actual.get("수정 승인", "")
        ).strip().upper()

        if decision not in ("", "Y", "N"):
            raise ValueError(
                "수정 승인 열에는 Y, N 또는 공백만 허용됩니다."
            )

        if not candidate:

            row["수정 승인"] = "N"
            held_count += 1

        else:

            candidate_count += 1

            if approval_mode == "all":
                accept = decision != "N"
            else:
                accept = decision == "Y"

            row["수정 승인"] = "Y" if accept else "N"

            if accept:
                approved_count += 1
            else:
                excluded_count += 1

        approved_rows.append(row)

    if sha256(generated_plan) != expected_sha256:
        raise ValueError("승인 처리 중 기존 수정계획 변경 감지")

    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)

    approved_path = output_dir / "승인된_수정계획.csv"

    if approved_path.exists():
        raise FileExistsError(approved_path)

    write_csv(
        approved_path,
        approved_rows,
        columns,
    )

    audit = {
        "version": "1.3",
        "approval_mode": approval_mode,
        "approved_at": datetime.now().astimezone().isoformat(),
        "explicit_user_approval": True,
        "generated_plan_sha256": expected_sha256,
        "reviewed_plan_sha256": reviewed_hash,
        "approved_plan_sha256": sha256(approved_path),
        "candidate_operations": candidate_count,
        "approved_operations": approved_count,
        "excluded_operations": excluded_count,
        "non_candidate_plan_rows": held_count,
    }

    audit_path = approved_path.with_suffix(".audit.json")

    audit_path.write_text(
        json.dumps(audit, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )

    return {
        "path": str(approved_path),
        "audit": audit,
    }

'''


AUDIT_SAVE = r'''
        # V1.3 실제 승인에 사용된 계획 및 승인 이력 보존
        approved_copy = other / "승인된_수정계획.csv"
        audit_copy = other / "수정승인이력.json"

        copy_exclusive(plan_csv, approved_copy)

        if sha256(approved_copy) != plan_hash:
            raise ValueError("승인계획 저장 후 해시 불일치")

        audit_source = plan_csv.with_suffix(".audit.json")

        if audit_source.is_file():

            approval_audit = json.loads(
                audit_source.read_text(encoding="utf-8")
            )

            if approval_audit.get("approved_plan_sha256") != plan_hash:
                raise ValueError("승인 이력과 실제 계획 불일치")

        else:

            # 기존 V1.2 직접 호출 방식의 호환성 유지
            approval_audit = {
                "approval_mode": "legacy",
                "approved_plan_sha256": plan_hash,
                "note": "기존 수정 엔진 직접 호출",
            }

        audit_copy.write_text(
            json.dumps(
                approval_audit,
                ensure_ascii=False,
                indent=2
            ),
            encoding="utf-8",
        )

'''


VERIFY_APPROVAL = r'''
    # V1.3 승인 기록과 실제 사용된 계획의 무결성 검증
    if manifest.get("version") == "1.3":

        approved_copy = other / "승인된_수정계획.csv"
        audit_copy = other / "수정승인이력.json"

        if not approved_copy.is_file() or not audit_copy.is_file():
            raise ValueError("⑤ 승인 기록 파일 누락")

        if sha256(approved_copy) != manifest["plan_sha256"]:
            raise ValueError("승인된 수정계획 변경 감지")

        if sha256(audit_copy) != manifest["approval_audit_sha256"]:
            raise ValueError("수정 승인 이력 변경 감지")

'''


# =========================================================
# 2. Gradio 일괄 승인 기능
# =========================================================

UI_FUNCTIONS = r'''

def dg_prepare_approval(report, folder):
    """생성한 수정계획을 세션 상태에 자동 연결한다."""

    from dataguard_full_dataset import sha256, read_csv

    try:

        report_hash = sha256(report) if report else None

        msg, plan, preview = dg_prepare_from_report(report, folder)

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

'''


# =========================================================
# 3. README 변경 내용
# =========================================================

README_UPDATE = """

## V1.3 — 수정계획 일괄 승인 및 자동 연결

### 개발 목적

수정계획을 검토한 담당자가 CSV를 다운로드하고 각 작업에
Y를 입력한 뒤 재업로드해야 하는 반복 수작업을 개선합니다.

### 승인 방식

| 승인 방식 | 처리 기준 |
| --- | --- |
| 전체 일괄 승인 (기본값) | 검증된 수정 후보 전체 승인 |
| 개별 승인 | 수정 승인 열에 Y를 입력한 작업만 승인 |
| N 표시 | 수정 제외 |
| 목표값 불명확 및 파일명 공백 | 자동 승인 제외 |

전체 일괄 승인에서는 CSV를 다시 업로드할 필요가 없습니다.
단, 컬럼 제거 등의 영향 범위를 확인하고 UI 승인 체크박스를
명시적으로 선택해야 합니다.

선택적으로 검토한 CSV를 업로드하여 N 작업을 제외할 수 있습니다.

### 실행 흐름

1. ④ 보완결과서 불러오기
2. 원본 라벨링데이터 폴더 지정
3. 수정계획 생성
4. 수정계획 및 영향 범위 검토
5. 전체 일괄 승인 또는 개별 승인 선택
6. 실제 수정 승인 체크박스 선택
7. 실제 데이터 수정 및 전체 보완 데이터셋 생성
8. ⑥ 재검증 결과 최종 Excel 반영

### 감사 추적 및 데이터 보존

- 원본 수정계획 CSV는 수정하지 않습니다.
- 프로그램이 실제 승인된 계획의 사본을 생성합니다.
- `승인된_수정계획.csv`를 3.Other_1차 폴더에 저장합니다.
- `수정승인이력.json`에 승인 방식, 시각, 승인 작업 수,
  계획 SHA256을 기록합니다.
- 보고서, 원본, 수정계획이 달라지면 실행을 차단합니다.
- 기존 V1.2의 전체 데이터셋 생성 및 원본 보존 기능을 유지합니다.
- 정상, 수정, 보류 파일 모두 `_1차` 이름으로 생성합니다.
- ⑥ 실행 전 승인계획, 수정로그 및 전체 수정본을 재검증합니다.
- 전체 데이터셋 생성과 실제 오류 수정 완료 건수는 구분합니다.
- 기존 V1.2 결과물의 검증 기능도 유지합니다.

Human-in-the-Loop를 유지하면서 불필요한 수작업을 최소화하는
승인 기반 데이터 보완 자동화 기능입니다.

"""


# =========================================================
# 4. 기존 프로젝트 소스 수정
# =========================================================

def main():

    for name in FILES:

        if not (ROOT / name).is_file():
            raise FileNotFoundError(
                f"프로젝트 루트에서 파일을 찾을 수 없습니다: {name}"
            )

    texts = {
        name: (ROOT / name).read_text(encoding="utf-8-sig")
        for name in FILES
    }

    if "def prepare_approved_plan(" in texts[
        "dataguard_full_dataset.py"
    ]:
        raise RuntimeError("이미 V1.3 패치가 적용되어 있습니다.")

    # -----------------------------------------------------
    # A. dataguard_full_dataset.py
    # -----------------------------------------------------

    name = "dataguard_full_dataset.py"
    text = texts[name]

    text = replace_once(
        text,
        "        manifest = {",
        AUDIT_SAVE + "\n        manifest = {",
    )

    text = replace_once(
        text,
        '            "version": "1.2",',
        '            "version": "1.3",\n'
        '            "approval_audit_sha256": sha256(audit_copy),',
    )

    text = replace_once(
        text,
        '    if sha256(report_file) != manifest["report_sha256"]:',
        VERIFY_APPROVAL
        + '\n    if sha256(report_file) != manifest["report_sha256"]:',
    )

    texts[name] = text.rstrip() + "\n\n" + APPROVAL_ENGINE

    # -----------------------------------------------------
    # B. dataguard_gradio_ui_v3.py
    # -----------------------------------------------------

    name = "dataguard_gradio_ui_v3.py"
    text = texts[name]

    text = replace_once(
        text,
        "def dg_apply_report_plan(plan,folder,destination,approved,report):",
        UI_FUNCTIONS
        + "\ndef dg_apply_report_plan(plan,folder,destination,approved,report):",
    )

    text = text.replace(
        "CSV는 Y 승인 작업만 실제 수정합니다.",
        "CSV는 전체 일괄 승인 또는 개별 승인을 지원합니다.",
    )

    text = text.replace(
        "CSV 계획에서 승인할 작업의 수정 승인 열에 Y를 입력하세요. "
        "나머지는 보류합니다.",
        "수정계획과 영향 범위를 검토하세요. "
        "전체 일괄 승인 또는 개별 승인을 선택할 수 있습니다.",
    )

    text = text.replace(
        "수정계획 CSV (CSV 사업: 승인 작업 Y / JSON 사업: 기존 방식)",
        "생성된 수정계획 CSV (일괄 승인 시 재업로드 불필요)",
    )

    text = text.replace(
        "수정계획 미리보기 (최대 40건)",
        "수정계획 미리보기 (CSV 최대 200건 / JSON 최대 40건)",
    )

    text = replace_once(
        text,
        "                approved_plan=gr.File("
        "label='검토한 수정계획 CSV 업로드',"
        "file_types=['.csv'],type='filepath')",
        '''                generated_plan_state = gr.State(None)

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
                )''',
    )

    text = replace_once(
        text,
        "                apply_approval=gr.Checkbox("
        "label='수정계획과 영향 범위를 확인했고 수정본 생성을 승인합니다. "
        "(CSV 사업: Y 작업만, JSON 사업: 기존 방식)',value=False)",
        """                apply_approval = gr.Checkbox(
                    label=(
                        '수정계획 전체와 컬럼 제거 등 영향 범위를 확인했으며 '
                        '선택한 승인 방식에 따른 실제 데이터 수정을 승인합니다.'
                    ),
                    value=False,
                )""",
    )

    text = text.replace(
        "식별자·참조 의존성을 검토한 뒤 Y를 입력하세요.",
        "식별자·참조 의존성을 검토한 뒤 승인하세요.",
    )

    text = text.replace(
        "원본/기존 수정본 덮어쓰기 금지. JSON은 기존 승인 방식 유지.",
        "원본/기존 수정본 덮어쓰기 금지. "
        "수정값 불명확 항목은 일괄 승인 대상에서 제외합니다.",
    )

    text = replace_once(
        text,
        """        plan_button.click(dg_prepare_from_report,
            [report_for_edit,source_dir],[plan_notice,plan_csv,plan_preview],concurrency_limit=1)""",
        """        plan_button.click(
            dg_prepare_approval,
            [report_for_edit, source_dir],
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
            dg_clear_generated_plan,
            inputs=None,
            outputs=reset_outputs,
        )

        source_dir.change(
            dg_clear_generated_plan,
            inputs=None,
            outputs=reset_outputs,
        )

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
        )""",
    )

    text = replace_once(
        text,
        """        apply_button.click(dg_apply_report_plan,
            [approved_plan,source_dir,destination_dir,apply_approval,report_for_edit],
            [apply_notice,verified_csv,verified_state,corrected_folder,corrected_files],concurrency_limit=1)""",
        """        apply_button.click(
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
        )""",
    )

    texts[name] = text

    # -----------------------------------------------------
    # C. README.md
    # -----------------------------------------------------

    name = "README.md"
    text = texts[name]

    text = text.replace(
        "**개발 현황 | 2026-12-01**",
        "**개발 현황 | 2026-12-02 · V1.3**",
    )

    text = text.replace(
        "**실제 JSON 수정본 생성**",
        "**CSV·JSON 승인 기반 실제 수정 및 전체 보완 데이터셋 생성**",
        1,
    )

    texts[name] = text.rstrip() + "\n\n" + README_UPDATE

    # -----------------------------------------------------
    # D. 저장 전 문법 검사
    # -----------------------------------------------------

    for name, content in texts.items():

        if name.endswith(".py"):
            compile(content, name, "exec")

    # -----------------------------------------------------
    # E. 기존 소스 백업 및 패치 적용
    # -----------------------------------------------------

    backup = ROOT / (
        "_backup_v12_"
        + datetime.now().strftime("%Y%m%d_%H%M%S")
    )

    backup.mkdir(exist_ok=False)

    for name in FILES:
        shutil.copy2(ROOT / name, backup / name)

    try:

        for name, content in texts.items():

            (ROOT / name).write_text(
                content,
                encoding="utf-8",
            )

    except Exception:

        for name in FILES:
            shutil.copy2(backup / name, ROOT / name)

        raise

    print("=" * 65)
    print("DataGuard Agent V1.3 패치 적용 완료")
    print("=" * 65)

    for name in FILES:
        print("[수정 완료]", name)

    print("\nV1.2 소스 백업:", backup)
    print("\n실행:")
    print("python dataguard_gradio_ui_v3.py")


if __name__ == "__main__":
    main()
