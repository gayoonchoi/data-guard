
# -*- coding: utf-8 -*-
"""
DataGuard Agent V1.1 -> V1.2
전체 보완 데이터셋 생성 기능 패치

실행:
    python upgrade_dataguard_v12.py
"""

from pathlib import Path
from datetime import datetime
import shutil

ROOT = Path(__file__).resolve().parent

FILES = [
    "dataguard_csv_report_editor.py",
    "dataguard_report_data_editor.py",
    "dataguard_gradio_ui_v3.py",
    "csv_row_mapping.py",
    "README.md",
]

NEW_MODULE = r'''
# -*- coding: utf-8 -*-
"""DataGuard V1.2: 전체 보완 데이터셋 생성 및 무결성 확인."""

from pathlib import Path
from datetime import datetime
from uuid import uuid4
import csv
import hashlib
import json
import os
import shutil
import tempfile


MANIFEST_NAME = "전체데이터셋_검증요약.json"
INVENTORY_NAME = "전체파일_검증목록.csv"


def sha256(path):
    h = hashlib.sha256()

    with Path(path).open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)

    return h.hexdigest()


def scan_files(root):
    """원본 파일 전체 탐색. 링크 및 연결 디렉터리는 자동 처리하지 않는다."""
    root = Path(root).resolve()
    result = {}

    if not root.is_dir():
        raise ValueError("라벨링데이터 폴더가 없습니다.")

    for current, dirs, files in os.walk(root, followlinks=False):
        current = Path(current)

        for name in dirs + files:
            p = current / name

            is_junction = getattr(
                p, "is_junction", lambda: False
            )

            if p.is_symlink() or is_junction():
                raise ValueError(
                    f"링크 또는 연결 경로 확인 필요: {p}"
                )

            if not p.resolve().is_relative_to(root):
                raise ValueError(f"원본 경로 이탈: {p}")

        for name in files:
            p = current / name

            if p.is_file():
                result[p.relative_to(root)] = p

    return result


def revised_relative_path(rel):
    """확장자 직전에 _1차 추가. 기존 _1차는 중복하지 않는다."""
    rel = Path(rel)

    stem = rel.stem

    if not stem.endswith("_1차"):
        stem += "_1차"

    return rel.parent / (stem + rel.suffix)


def read_csv(path):
    with Path(path).open(
        "r", encoding="utf-8-sig", newline=""
    ) as f:
        reader = csv.DictReader(f)
        return reader.fieldnames, list(reader)


def write_csv(path, rows, columns):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)

    with path.open(
        "w", encoding="utf-8-sig", newline=""
    ) as f:
        writer = csv.DictWriter(
            f,
            fieldnames=columns,
            extrasaction="ignore",
        )
        writer.writeheader()
        writer.writerows(rows)


def copy_exclusive(source, target):
    """원본 그대로 복사하되 기존 파일은 덮어쓰지 않는다."""
    source = Path(source)
    target = Path(target)

    target.parent.mkdir(parents=True, exist_ok=True)

    with source.open("rb") as fin:
        with target.open("xb") as fout:
            shutil.copyfileobj(fin, fout)

    shutil.copystat(source, target)


def check_json_plan(
    plan_csv, report_file, source_root, workdir
):
    """
    JSON 수정계획을 원본과 다시 대조한다.
    수정 승인 열 이외의 변경은 허용하지 않는다.
    """
    from dataguard_report_data_editor import make_plan

    regenerated = make_plan(
        report_file,
        source_root,
        workdir,
    )

    cols1, supplied = read_csv(plan_csv)
    cols2, expected = read_csv(regenerated["path"])

    if cols1 != cols2 or len(supplied) != len(expected):
        raise ValueError("JSON 수정계획 형식 또는 행 수 변경")

    for actual, base in zip(supplied, expected):
        for key in cols2:
            if key == "수정 승인":
                continue

            if actual.get(key) != base.get(key):
                raise ValueError(
                    "JSON 수정계획 또는 원본 변경: "
                    "수정계획을 다시 생성하세요."
                )

    return len(expected)


def rewrite_log_paths(log_path, old_root, new_root):
    """임시 작업 폴더 경로를 최종 저장 경로로 변경."""
    columns, rows = read_csv(log_path)

    old_root = Path(old_root).resolve()
    new_root = Path(new_root).resolve()

    for row in rows:
        raw = row.get("저장 파일", "")

        if not raw:
            continue

        path = Path(raw).resolve()

        if not path.is_relative_to(old_root):
            raise ValueError("검증로그 저장 경로 이탈")

        row["저장 파일"] = str(
            new_root / path.relative_to(old_root)
        )

    write_csv(log_path, rows, columns)


def apply_full_dataset(
    legacy_apply,
    plan_csv,
    source_folder,
    destination_parent,
    authorized,
    report_file=None,
    mode="json",
):
    """
    기존 수정 엔진은 유지하고,
    정상/보류 파일까지 포함한 전체 데이터셋을 생성한다.
    """

    from dataguard_report_data_editor import (
        _project_id,
        _project_output_root,
    )

    if not authorized:
        raise ValueError("전체 보완 데이터셋 생성 승인이 필요합니다.")

    if not report_file or not Path(report_file).is_file():
        raise ValueError("④ 보완결과서 Excel을 지정하세요.")

    source_root = Path(source_folder).resolve()
    report_file = Path(report_file).resolve()
    plan_csv = Path(plan_csv).resolve()

    _, plan_rows = read_csv(plan_csv)

    project_id = _project_id(report_file, plan_rows)

    output_base = _project_output_root(
        destination_parent,
        project_id,
    ).resolve()

    if (
        output_base == source_root
        or output_base.is_relative_to(source_root)
        or source_root.is_relative_to(output_base)
    ):
        raise ValueError("원본과 보완본 저장 폴더를 분리하세요.")

    sources = scan_files(source_root)

    if not sources:
        raise ValueError("원본 라벨링데이터가 0개입니다.")

    # 전체 파일의 변경 전 해시 기록
    original_hashes = {
        rel: sha256(path)
        for rel, path in sources.items()
    }

    report_hash = sha256(report_file)
    plan_hash = sha256(plan_csv)

    # Windows 파일명 충돌 방지
    targets = {}
    seen = set()

    for rel in sources:
        new_rel = revised_relative_path(rel)
        key = new_rel.as_posix().casefold()

        if key in seen:
            raise ValueError(f"보완 파일명 충돌: {new_rel}")

        seen.add(key)
        targets[rel] = new_rel

    # 이전 실행 폴더가 있으면 별도의 신규 실행 폴더 사용
    final_root = output_base / "보완_1차"

    if final_root.exists():
        run_id = (
            datetime.now().strftime("%Y%m%d_%H%M%S")
            + "_" + uuid4().hex[:6]
        )

        final_root = (
            output_base / f"실행_{run_id}" / "보완_1차"
        )

    final_root.parent.mkdir(parents=True, exist_ok=True)

    label_name = "2.라벨링데이터_1차"
    other_name = "3.Other_1차"

    final_label = final_root / label_name

    inventory = []

    # 전체 데이터 생성 및 검증에 성공한 경우에만 최종 폴더 공개
    with tempfile.TemporaryDirectory(
        prefix="dataguard_stage_",
        dir=final_root.parent,
    ) as temp:

        temp = Path(temp)

        total_json_errors = None

        if mode == "json":
            total_json_errors = check_json_plan(
                plan_csv,
                report_file,
                source_root,
                temp / "plan_check",
            )

        # 기존 엔진을 임시 경로에서 실행
        result = legacy_apply(
            plan_csv,
            source_root,
            temp,
            authorized,
            report_file=report_file,
        )

        staged_label = Path(result["output_dir"]).resolve()
        staged_root = staged_label.parent

        staged_label.mkdir(parents=True, exist_ok=True)

        other = staged_root / other_name
        other.mkdir(parents=True, exist_ok=True)

        (staged_root / "1.원천데이터_1차").mkdir(
            parents=True, exist_ok=True
        )

        modified = {
            Path(p).resolve()
            for p in result.get("created_files", [])
        }

        expected_targets = {
            (staged_label / rel).resolve()
            for rel in targets.values()
        }

        if not modified.issubset(expected_targets):
            raise ValueError("수정 엔진이 예상하지 않은 파일을 생성했습니다.")

        # 수정되지 않은 정상/보류 데이터까지 전체 복사
        for rel, source in sources.items():

            target = staged_label / targets[rel]

            if sha256(source) != original_hashes[rel]:
                raise ValueError(f"작업 중 원본 변경: {rel}")

            if target.resolve() in modified:

                if not target.is_file():
                    raise ValueError(f"수정본 누락: {target}")

                status = "실제 수정 및 저장"

            else:

                if target.exists():
                    raise ValueError(f"예상하지 않은 기존 파일: {target}")

                copy_exclusive(source, target)
                status = "원본 복사 (정상 또는 보류)"

            new_hash = sha256(target)

            # 복사 파일은 원본과 내용이 완전히 같아야 한다.
            if target.resolve() not in modified:
                if new_hash != original_hashes[rel]:
                    raise ValueError(f"복사본 내용 불일치: {rel}")

            inventory.append({
                "원본 상대경로": rel.as_posix(),
                "보완 상대경로": targets[rel].as_posix(),
                "처리 상태": status,
                "원본SHA256": original_hashes[rel],
                "보완본SHA256": new_hash,
            })

        # 전체 파일 수 및 상대경로 검증
        staged_files = scan_files(staged_label)

        if set(staged_files) != set(targets.values()):
            raise ValueError("보완 데이터셋 파일 누락 또는 추가 발생")

        # 원본 파일 수와 내용 변경 여부 최종 확인
        current_sources = scan_files(source_root)

        if set(current_sources) != set(sources):
            raise ValueError("작업 중 원본 파일 목록 변경")

        for rel, source in current_sources.items():
            if sha256(source) != original_hashes[rel]:
                raise ValueError(f"원본 무결성 확인 실패: {rel}")

        if sha256(report_file) != report_hash:
            raise ValueError("작업 중 보완결과서 변경")

        if sha256(plan_csv) != plan_hash:
            raise ValueError("작업 중 승인 계획 변경")

        log = Path(result["csv"]).resolve()

        if not log.is_file() or not log.is_relative_to(staged_root):
            raise ValueError("⑤ 수정검증로그 확인 실패")

        # ⑥에서 실제 최종 경로를 읽도록 로그 수정
        rewrite_log_paths(log, staged_root, final_root)

        counts = result["counts"]

        success = counts.get("실제 수정·재검증 완료", 0)

        if total_json_errors is not None:
            counts["수정 보류"] = max(
                0, total_json_errors - success
            )

        counts.update({
            "원본 전체 파일": len(sources),
            "보완 전체 파일": len(inventory),
            "실제 수정 파일": len(modified),
            "원본 복사 파일": len(inventory) - len(modified),
        })

        columns = [
            "원본 상대경로",
            "보완 상대경로",
            "처리 상태",
            "원본SHA256",
            "보완본SHA256",
        ]

        write_csv(
            other / INVENTORY_NAME,
            inventory,
            columns,
        )

        manifest = {
            "version": "1.2",
            "mode": mode,
            "project_id": project_id,
            "report_sha256": report_hash,
            "plan_sha256": plan_hash,
            "verification_log": log.name,
            "verification_log_sha256": sha256(log),
            "inventory_sha256": sha256(other / INVENTORY_NAME),
            "counts": counts,
            "source_root": str(source_root),
            "output_root": str(final_label),
            "note": (
                "전체 파일의 존재 및 무결성을 확인했습니다. "
                "모든 구문·다양성·의미 오류가 해소됐다는 뜻은 아닙니다."
            ),
        }

        (other / MANIFEST_NAME).write_text(
            json.dumps(manifest, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )

        final_log = final_root / log.relative_to(staged_root)

        if final_root.exists():
            raise FileExistsError("기존 보완 데이터셋 덮어쓰기 금지")

        # 임시 경로에서 완성한 데이터셋을 최종 위치로 이동
        staged_root.rename(final_root)

    result.update({
        "csv": str(final_log),
        "output_dir": str(final_label),
        "created_files": [
            str(final_label / targets[rel])
            for rel in sources
        ],
        "counts": counts,
        "manifest": str(
            final_root / other_name / MANIFEST_NAME
        ),
    })

    return result


def verify_run(report_file, verified_csv):
    """⑥ 실행 직전에 전체 데이터셋 및 로그의 무결성을 다시 확인."""

    verified_csv = Path(verified_csv).resolve()
    other = verified_csv.parent

    manifest_path = other / MANIFEST_NAME
    inventory_path = other / INVENTORY_NAME

    if not manifest_path.is_file():
        raise ValueError("V1.2 전체 데이터셋 검증요약이 없습니다.")

    manifest = json.loads(
        manifest_path.read_text(encoding="utf-8")
    )

    if sha256(report_file) != manifest["report_sha256"]:
        raise ValueError("⑤ 실행 이후 보완결과서가 변경되었습니다.")

    if verified_csv.name != manifest["verification_log"]:
        raise ValueError("⑤ 검증로그 파일명이 일치하지 않습니다.")

    if sha256(verified_csv) != manifest["verification_log_sha256"]:
        raise ValueError("⑤ 검증로그 변경 감지")

    if sha256(inventory_path) != manifest["inventory_sha256"]:
        raise ValueError("전체 파일 검증목록 변경 감지")

    label = other.parent / "2.라벨링데이터_1차"

    _, rows = read_csv(inventory_path)

    actual = scan_files(label)

    expected = {
        Path(r["보완 상대경로"]): r
        for r in rows
    }

    if len(expected) != len(rows):
        raise ValueError("전체 파일 검증목록 중복")

    if set(actual) != set(expected):
        raise ValueError("보완본 파일 누락 또는 추가 감지")

    for rel, path in actual.items():
        if sha256(path) != expected[rel]["보완본SHA256"]:
            raise ValueError(f"보완본 변경 감지: {rel}")

    return other
'''


def replace_once(text, old, new):
    """기존 코드 구조가 다를 경우 임의로 수정하지 않는다."""
    count = text.count(old)

    if count != 1:
        raise RuntimeError(
            f"패치 대상 위치 확인 실패 ({count}개): {old[:100]}"
        )

    return text.replace(old, new, 1)


def add_engine_wrapper(text, mode):
    wrapper = f'''

# DataGuard V1.2 전체 데이터셋 생성 연동
_apply_plan_v11 = apply_plan


def apply_plan(
    plan_csv,
    source_folder,
    destination_parent,
    authorized,
    report_file=None,
):
    from dataguard_full_dataset import apply_full_dataset

    return apply_full_dataset(
        _apply_plan_v11,
        plan_csv,
        source_folder,
        destination_parent,
        authorized,
        report_file=report_file,
        mode="{mode}",
    )
'''
    return text.rstrip() + "\n" + wrapper


def main():
    for filename in FILES:
        if not (ROOT / filename).is_file():
            raise FileNotFoundError(filename)

    if (ROOT / "dataguard_full_dataset.py").exists():
        raise RuntimeError(
            "V1.2 모듈이 이미 존재합니다. 중복 패치를 중단합니다."
        )

    texts = {
        filename: (ROOT / filename).read_text(
            encoding="utf-8-sig"
        )
        for filename in FILES
    }

    # 1. CSV 수정 엔진 전체 데이터셋 연동
    name = "dataguard_csv_report_editor.py"
    texts[name] = add_engine_wrapper(texts[name], "csv")

    # 2. JSON 수정 엔진 전체 데이터셋 연동
    name = "dataguard_report_data_editor.py"
    text = texts[name]

    # ⑥에서 실제 수정로그의 시트 및 Excel 행까지 대조
    text = replace_once(
        text,
        "                for r in logrows:\n"
        "                    try:",
        "                for r in logrows:\n"
        "                    if r.get('시트') != ws.title:\n"
        "                        continue\n"
        "                    if str(r.get('Excel 행')) != str(rowno):\n"
        "                        continue\n"
        "                    try:",
    )

    # 단순 복사 파일이 수정 완료로 집계되는 문제 방지
    text = replace_once(
        text,
        "                    after_cell.value=simple+"
        "' 수정본 값 재검증 완료'\n"
        "                    if note_col:ws.cell(rowno,note_col).value="
        "'실제 수정본 값 확인 · ⑤ 수정 이력 미확인'",
        "                    after_cell.value=simple+"
        "' 목표값 확인 (⑤ 실제 수정 이력 미확인)'\n"
        "                    if note_col:ws.cell(rowno,note_col).value="
        "'보완 완료 집계 제외'\n"
        "                    counts['수정 이력 미확인'] += 1\n"
        "                    continue",
    )

    texts[name] = add_engine_wrapper(text, "json")

    # 3. Gradio UI 변경
    name = "dataguard_gradio_ui_v3.py"
    text = texts[name]

    start = text.index(
        "        msg = (f'**⑤ 실제 파일 수정 결과**"
    )

    end = text.index(
        "        preview = pd.DataFrame(",
        start,
    )

    text = text[:start] + '''
        msg = (
            f'**⑤ 전체 보완 데이터셋 생성 완료**  \\\\n'
            f'원본 전체 파일: {c["원본 전체 파일"]:,}개  \\\\n'
            f'보완 전체 파일: {c["보완 전체 파일"]:,}개  \\\\n'
            f'실제 수정 파일: {c["실제 수정 파일"]:,}개  \\\\n'
            f'원본 복사 파일: {c["원본 복사 파일"]:,}개  \\\\n'
            f'수정·재검증 완료: {c["실제 수정·재검증 완료"]:,}건  \\\\n'
            f'보류: {c["수정 보류"]:,}건  \\\\n'
            f'**저장 폴더:** `{folder_path}`  \\\\n'
            '원본 보존 및 전체 파일 수·무결성 확인.'
        )

        if c["실제 수정 파일"] == 0:
            msg += (
                '\\\\n\\\\n⚠️ 전체 파일은 생성됐지만 실제 수정 파일은 0개입니다. '
                '승인 상태와 수정 보류 항목을 확인하세요.'
            )

''' + text[end:]

    # ⑥은 ⑤에서 실제 생성한 실행 폴더 사용
    text = replace_once(
        text,
        "        base_dir = _project_output_root("
        "destination or Path.home() / 'Desktop', project)\n"
        "        r=finalize_excel(report,verified,"
        "base_dir/'보완_1차'/'3.Other_1차')",
        "        from dataguard_full_dataset import verify_run\n"
        "        run_dir = verify_run(report, verified)\n"
        "        r=finalize_excel(report, verified, run_dir)",
    )

    text = text.replace(
        "CSV의 컬럼 작업은 파일 전체에 적용되며, "
        "수정 승인 열에 Y를 명시한 작업만 "
        "별도 `_1차.csv`로 저장합니다.",
        "CSV는 Y 승인 작업만 실제 수정합니다. "
        "정상 및 보류 데이터도 포함하여 전체 보완 데이터셋을 "
        "생성하고 모든 파일명에 `_1차`를 붙입니다.",
    )

    text = text.replace(
        "승인된 변경값 적용 · 수정본 생성 · 재검증",
        "승인된 오류 실제 수정 · 전체 보완 데이터셋 생성 · 재검증",
    )

    text = text.replace(
        "이번 실행에서 생성된 _1차.json / _1차.csv 파일 (최대 200개)",
        "전체 보완 데이터셋 파일 목록 (최대 200개)",
    )

    texts[name] = text

    # 4. ChatGPT 요청 프롬프트 정책
    name = "csv_row_mapping.py"

    texts[name] += '''

# V1.2 전체 데이터셋 생성 정책
_prompt_policy_v11 = prompt_policy


def prompt_policy(inspection, mode="auto"):
    return _prompt_policy_v11(inspection, mode) + """

[전체 보완 데이터셋 생성 정책 - V1.2]
- ④에서는 보완결과서 작성 및 수정 제안만 수행합니다.
- ⑤에서는 승인된 오류를 실제 데이터에 수정합니다.
- 수정된 파일뿐 아니라 정상 및 보류 데이터를 모두 포함합니다.
- 모든 보완 대상 라벨링 파일은 확장자 앞에 _1차를 붙입니다.
- 원본의 상대경로, 파일 수, 데이터 행 순서를 유지합니다.
- 미확인 오류는 임의 수정하지 않고 원본값과 보류 상태를 보존합니다.
- ⑥에서는 실제 수정 이력과 수정본 재검증을 확인한 항목만
  보완 완료로 반영합니다.
- 전체 데이터셋 생성과 전체 오류 해결은 구분합니다.
"""
'''

    # 5. README 업데이트
    name = "README.md"

    texts[name] += """

## V1.2 — 전체 보완 데이터셋 생성

- CSV 및 JSON 실제 수정 엔진에 전체 데이터셋 생성 기능을 연결.
- 정상, 수정, 보류 파일을 모두 포함한 전체 라벨링데이터 저장.
- 모든 보완 대상 파일에 `_1차` 접미사 적용.
- 원본 상대경로 및 확장자 유지.
- 원본 복사 파일의 SHA256 비교 및 전체 파일 수 검증.
- 전체 파일 검증목록과 데이터셋 검증요약 생성.
- 기존 결과물은 덮어쓰지 않고 별도 실행 폴더에 저장.
- CSV는 수정 승인 열에 Y를 입력한 작업만 실제 수정.
- JSON의 기존 승인 정책 유지.
- ⑥ 실행 전 전체 보완 파일과 검증로그의 무결성 재확인.
- 실제 수정 이력이 없는 JSON 항목은 수정 완료 집계 제외.
- 위 내용은 이전 버전의 수정 파일만 저장하는 정책을 대체함.

전체 보완 데이터셋 생성은 모든 품질 오류의 해결을 의미하지
않습니다. 보류 항목 및 지원하지 않는 규칙은 추가 검토가
필요합니다.
"""

    texts["dataguard_full_dataset.py"] = NEW_MODULE.lstrip()

    # 실제 저장 전 문법 검사
    for filename, text in texts.items():
        if filename.endswith(".py"):
            compile(text, filename, "exec")

    # 기존 파일 백업
    backup = ROOT / (
        "_backup_v11_"
        + datetime.now().strftime("%Y%m%d_%H%M%S")
    )

    backup.mkdir(exist_ok=False)

    for filename in FILES:
        shutil.copy2(ROOT / filename, backup / filename)

    try:
        for filename, text in texts.items():
            (ROOT / filename).write_text(
                text,
                encoding="utf-8",
            )

    except Exception:
        for filename in FILES:
            shutil.copy2(backup / filename, ROOT / filename)

        (ROOT / "dataguard_full_dataset.py").unlink(
            missing_ok=True
        )

        raise

    print("=" * 60)
    print("DataGuard Agent V1.2 패치 적용 완료")
    print("=" * 60)

    for filename in texts:
        print("[OK]", filename)

    print("\n기존 소스 백업:", backup)
    print("실행: python dataguard_gradio_ui_v3.py")


if __name__ == "__main__":
    main()
