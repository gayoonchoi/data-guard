
# -*- coding: utf-8 -*-
"""
DataGuard Agent V1.3 -> V1.4

⑥ 최종 보완결과서 파일명 표준화
CSV / JSON 공통 적용

실행:
    python upgrade_dataguard_v14.py
"""

from pathlib import Path
from datetime import datetime
from uuid import uuid4

import inspect
import shutil
import re


ROOT = Path(__file__).resolve().parent

FILES = [
    "dataguard_csv_report_editor.py",
    "dataguard_report_data_editor.py",
    "dataguard_gradio_ui_v3.py",
    "README.md",
]


# =========================================================
# 1. 최종 보완결과서 파일명 공통 함수
# =========================================================

def final_report_filename(report):

    name = Path(
        str(report).replace("\\", "/")
    ).name

    stem = Path(name).stem

    # Gradio 임시 해시 제거
    stem = re.sub(
        r"^(?:[0-9a-fA-F]{8}_)+",
        "",
        stem
    )

    # 사업번호, 사업명, 보완차수, 작성일 추출
    match = re.fullmatch(
        r"\((?P<project>\d{1,4})\)"
        r"(?:\(보완_\d+차\))?"
        r"(?P<body>"
        r"구문정확성_보완결과서_.+_"
        r"(?P<round>[1-9]\d*)차_"
        r"(?:\d{8}|\d{6})"
        r")"
        r"(?:"
        r"_(?:CSV재검증반영|실제데이터수정검증반영)"
        r"_\d+건"
        r"(?:_(?:\d{8}_\d{6}_)?[0-9a-fA-F]{4,32})?"
        r"|_최종반영"
        r"|_실제데이터보완완료"
        r"|\s*\(\d+\)"
        r")*",
        stem
    )

    if not match:
        raise ValueError(
            "보완결과서 파일명 형식 확인 필요: " + name
        )

    project = match.group("project").zfill(3)
    round_no = match.group("round")
    body = match.group("body")

    filename = (
        f"({project})(보완_{round_no}차)"
        f"{body}.xlsx"
    )

    if re.search(r'[<>:"/\\|?*\x00-\x1f]', filename):
        raise ValueError("지원하지 않는 파일명 문자")

    return filename


def save_final_report(workbook, report, output_dir):

    """
    표준 파일명으로 저장한다.
    동일 이름이 존재하면 별도 폴더에 저장한다.
    원본 및 기존 결과서는 덮어쓰지 않는다.
    """

    output_dir = Path(output_dir).resolve()
    output_dir.mkdir(parents=True, exist_ok=True)

    filename = final_report_filename(report)

    target = output_dir / filename

    summary = target.with_name(
        target.stem + "_검증요약.txt"
    )

    if (
        target.exists()
        or summary.exists()
        or target.resolve() == Path(report).resolve()
    ):

        run_id = (
            datetime.now().strftime("%Y%m%d_%H%M%S")
            + "_" + uuid4().hex[:8]
        )

        separate_dir = output_dir / f"최종반영_{run_id}"

        separate_dir.mkdir(
            parents=True,
            exist_ok=False
        )

        target = separate_dir / filename

    # 기존 파일 덮어쓰기 방지
    with target.open("xb") as stream:
        workbook.save(stream)

    return target


def replace_once(text, old, new):

    count = text.count(old)

    if count != 1:
        raise RuntimeError(
            f"패치 위치 불일치 ({count}개): {old[:150]}"
        )

    return text.replace(old, new, 1)


# =========================================================
# 2. 파일명 테스트
# =========================================================

def test_filename():

    name = (
        "(007)구문정확성_보완결과서_"
        "기후 변수 임계 임산물 생산 예측 학습데이터"
        "_1차_261202"
    )

    expected = name.replace(
        "(007)",
        "(007)(보완_1차)",
        1
    ) + ".xlsx"

    cases = [
        name + ".xlsx",
        name + " (1).xlsx",
        "a4a5bb51_" + name + ".xlsx",
        (
            "a4a5bb51_" + name
            + "_CSV재검증반영_232154건_9240e8.xlsx"
        ),
        name + "_실제데이터수정검증반영_232154건.xlsx",
        (
            name
            + "_실제데이터수정검증반영_232154건"
            + "_20261202_170413_abcd.xlsx"
        ),
        expected,
    ]

    for case in cases:

        result = final_report_filename(case)

        assert result == expected, (case, result)

    # JSON 사업 및 2차 보완 테스트
    assert final_report_filename(
        "(017)구문정확성_보완결과서_"
        "터널 결함 이미지 데이터셋_2차_261202.xlsx"
    ) == (
        "(017)(보완_2차)구문정확성_보완결과서_"
        "터널 결함 이미지 데이터셋_2차_261202.xlsx"
    )

    print("[PASS] 파일명 테스트 8개")


# =========================================================
# 3. 기존 소스 수정
# =========================================================

def main():

    for name in FILES:

        if not (ROOT / name).is_file():
            raise FileNotFoundError(name)

    texts = {
        name: (ROOT / name).read_text(
            encoding="utf-8-sig"
        )
        for name in FILES
    }

    if "def final_report_filename(" in texts[
        "dataguard_report_data_editor.py"
    ]:
        raise RuntimeError(
            "V1.4가 이미 적용되어 있습니다."
        )

    # -----------------------------------------------------
    # A. JSON 수정 엔진 및 공통 함수
    # -----------------------------------------------------

    name = "dataguard_report_data_editor.py"
    text = texts[name]

    helpers = (
        inspect.getsource(final_report_filename)
        + "\n\n"
        + inspect.getsource(save_final_report)
        + "\n\n"
    )

    text = replace_once(
        text,
        "def _safe_json_file_index(root):",
        helpers + "def _safe_json_file_index(root):"
    )

    old = """        stem=_normalized_report_stem(report.name)
        total=len(checked_keys)
        target=output_dir/(stem+f'_실제데이터수정검증반영_{total}건.xlsx')
        if target.exists():
            suffix=datetime.now().strftime('%Y%m%d_%H%M%S')+'_'+uuid4().hex[:4]
            target=output_dir/(stem+f'_실제데이터수정검증반영_{total}건_{suffix}.xlsx')
        if target.resolve()==report.resolve():
            raise ValueError('원본 Excel은 덮어쓰지 않습니다.')
        wb.save(target)
        summary=output_dir/(target.stem+'_검증요약.txt')"""

    new = """        total=len(checked_keys)
        target=save_final_report(wb, report, output_dir)
        summary=target.with_name(target.stem+'_검증요약.txt')"""

    texts[name] = replace_once(text, old, new)

    # -----------------------------------------------------
    # B. CSV 수정 엔진
    # -----------------------------------------------------

    name = "dataguard_csv_report_editor.py"
    text = texts[name]

    text = replace_once(
        text,
        "from dataguard_report_data_editor import "
        "_project_output_root, _project_id, _safe_output_path",
        "from dataguard_report_data_editor import "
        "_project_output_root, _project_id, _safe_output_path, "
        "save_final_report"
    )

    text = replace_once(
        text,
        "        total=sum(counts.values()); "
        "target=output_dir/(report.stem+"
        "f'_CSV재검증반영_{total}건_'+"
        "uuid4().hex[:6]+'.xlsx')\n"
        "        wb.save(target)",
        "        total=sum(counts.values())\n"
        "        target=save_final_report(wb, report, output_dir)"
    )

    texts[name] = text

    # -----------------------------------------------------
    # C. Gradio 다운로드 파일명 표준화
    # -----------------------------------------------------

    name = "dataguard_gradio_ui_v3.py"
    text = texts[name]

    old = """        export_root = Path(tempfile.gettempdir()) / 'dataguard_report_exports'
        export_root.mkdir(parents=True,exist_ok=True)
        served = export_root / (uuid4().hex[:8] + '_' + Path(r['path']).name)"""

    new = """        # V1.4: 임시 ID는 파일명이 아니라 폴더명에 적용
        export_root = (
            Path(tempfile.gettempdir())
            / 'dataguard_report_exports'
            / uuid4().hex
        )
        export_root.mkdir(parents=True,exist_ok=False)
        served = export_root / Path(r['path']).name"""

    texts[name] = replace_once(text, old, new)

    # -----------------------------------------------------
    # D. README 업데이트
    # -----------------------------------------------------

    name = "README.md"
    text = texts[name]

    text = replace_once(
        text,
        "**개발 현황 | 2026-12-02 · V1.3**",
        "**개발 현황 | 2026-12-02 · V1.4**"
    )

    text = replace_once(
        text,
        "(017)구문정확성_보완결과서_터널 결함 이미지 "
        "데이터셋_1차_261201_실제데이터수정검증반영_13건.xlsx",
        "(017)(보완_1차)구문정확성_보완결과서_"
        "터널 결함 이미지 데이터셋_1차_261201.xlsx"
    )

    text = replace_once(
        text,
        "파일명 끝의 `13건`은 **예시**입니다. "
        "실제 출력 시 검증된 항목 수로 변경되며, "
        "모든 검사 오류가 수정되었다는 뜻은 아닙니다.",
        "V1.4부터 재검증 건수는 파일명에 포함하지 않고 "
        "화면 및 검증 결과에 기록합니다. "
        "최종본 생성은 모든 검사 오류의 해결을 의미하지 않습니다."
    )

    text += """

## V1.4 — 최종 보완결과서 파일명 표준화

- ⑥ 최종 Excel 파일명에 `(보완_N차)` 표기를 추가합니다.
- 사업번호 바로 뒤에 보완차수를 표시합니다.
- CSV 및 JSON 사업에 동일한 규칙을 적용합니다.
- 사업번호, 사업명, 기존 보완차수, 작성일을 유지합니다.
- 임시 해시, 재검증 건수, 랜덤 ID는 파일명에서 제외합니다.
- 재검증 완료 건수는 기존 화면 및 검증 기록에 유지합니다.
- 동일 파일명이 존재할 경우 별도 실행 폴더에 저장합니다.
- Gradio 다운로드용 임시 ID는 상위 폴더에 적용합니다.
- 원본 보고서와 기존 최종 보고서를 덮어쓰지 않습니다.
- ①~⑤의 검증, 수정계획, 승인 및 전체 데이터셋 생성 기능은
  변경하지 않습니다.

### 표준 파일명

```text
(사업번호)(보완_N차)구문정확성_보완결과서_사업명_N차_작성일.xlsx
```

예시:

```text
(007)(보완_1차)구문정확성_보완결과서_기후 변수 임계 임산물 생산 예측 학습데이터_1차_261202.xlsx
```
"""

    texts[name] = text

    # -----------------------------------------------------
    # E. 저장 전 테스트 및 문법 검사
    # -----------------------------------------------------

    test_filename()

    for name, content in texts.items():

        if name.endswith(".py"):

            compile(content, name, "exec")

            print("[PASS] Python 문법 검사:", name)

    # -----------------------------------------------------
    # F. 기존 파일 백업
    # -----------------------------------------------------

    backup = ROOT / (
        "_backup_v13_"
        + datetime.now().strftime("%Y%m%d_%H%M%S")
    )

    backup.mkdir(exist_ok=False)

    for name in FILES:
        shutil.copy2(ROOT / name, backup / name)

    # -----------------------------------------------------
    # G. 수정된 소스코드 저장
    # -----------------------------------------------------

    try:

        for name, content in texts.items():

            (ROOT / name).write_text(
                content,
                encoding="utf-8"
            )

            print("[수정 완료]", name)

    except Exception:

        for name in FILES:
            shutil.copy2(backup / name, ROOT / name)

        raise

    print("=" * 60)
    print("DataGuard Agent V1.4 패치 적용 완료")
    print("=" * 60)

    print("기존 V1.3 백업:", backup)

    print(
        "\n재실행: python dataguard_gradio_ui_v3.py"
    )


if __name__ == "__main__":
    main()
