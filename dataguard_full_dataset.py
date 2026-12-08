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
from dataguard_absence_policy import CHECK, ABSENCE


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

    def scan_error(exc):
        raise exc
    for current, dirs, files in os.walk(root, followlinks=False,onerror=scan_error):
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
    plan_csv, report_file, source_root, workdir, progress=None
):
    """
    JSON 수정계획을 원본과 다시 대조한다.
    수정 승인 열 이외의 변경은 허용하지 않는다.
    """
    from dataguard_report_data_editor import make_plan

    _, supplied = read_csv(plan_csv)
    policy = any(r.get("제외 정책")=="Y" for r in supplied)
    regenerated = make_plan(
        report_file,
        source_root,
        workdir, exclude_missing=policy,
        progress=(lambda stage,text: progress(1,text)) if progress else None,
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
    progress=None,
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

    if progress: progress(1, "원본 라벨링 폴더 탐색 중")
    sources = scan_files(source_root)

    if not sources:
        raise ValueError("원본 라벨링데이터가 0개입니다.")

    # 전체 파일의 변경 전 해시 기록
    original_hashes = {}
    for file_no,(rel,path) in enumerate(sources.items(),1):
        if progress and (file_no==1 or file_no%100==0 or file_no==len(sources) or len(sources)<=100):
            progress(1, f"원본 해시 기록 중 · {file_no-1:,}/{len(sources):,}개 완료 · {path.name}")
        original_hashes[rel] = sha256(path)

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
                progress=progress,
            )

        # 기존 엔진을 임시 경로에서 실행
        if progress: progress(1, "원본 해시 기록 완료 · 승인 계획과 원본 재대조 중")
        result = legacy_apply(
            plan_csv,
            source_root,
            temp,
            authorized,
            report_file=report_file,
            **({"progress": progress} if progress is not None else {}),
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
        if progress: progress(3, f"승인 작업 처리 완료 · 전체 파일 {len(sources):,}개 데이터셋 생성 중")
        for file_no,(rel, source) in enumerate(sources.items(),1):
            if progress and (file_no==1 or file_no%100==0 or file_no==len(sources) or len(sources)<=100):
                progress(3, f"전체 보완 데이터셋 구성 중 · {file_no-1:,}/{len(sources):,}개 확인 완료 · {rel.name}")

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
        if progress: progress(4, f"전체 파일 {len(inventory):,}개 구성 완료 · 파일 수 및 원본 무결성 재검증 중")
        staged_files = scan_files(staged_label)

        if set(staged_files) != set(targets.values()):
            raise ValueError("보완 데이터셋 파일 누락 또는 추가 발생")

        # 원본 파일 수와 내용 변경 여부 최종 확인
        current_sources = scan_files(source_root)

        if set(current_sources) != set(sources):
            raise ValueError("작업 중 원본 파일 목록 변경")

        for file_no,(rel, source) in enumerate(current_sources.items(),1):
            if progress and (file_no==1 or file_no%100==0 or file_no==len(current_sources) or len(current_sources)<=100):
                progress(4, f"원본 무결성 재검증 중 · {file_no-1:,}/{len(current_sources):,}개 완료 · {rel.name}")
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
        if progress: progress(4, "원본 및 전체 파일 확인 완료 · 검증로그 및 승인 이력 저장 중")
        rewrite_log_paths(log, staged_root, final_root)

        counts = result["counts"]

        success = counts.get("실제 수정·재검증 완료", 0)
        if mode == 'json':
            from dataguard_report_data_editor import EXCLUDED, EXISTING, _index_files, confirmed_absent, _read_json, _locate, _array_rules, _array_spec, _array_value_ok, _existing_value_ok
            from dataguard_value_rules import read_string_rules
            cols, log_rows = read_csv(log)
            final_index = _index_files(staged_label)
            excluded_rows = [r for r in log_rows if r.get('처리 상태')==EXCLUDED]
            for r in excluded_rows:
                if not confirmed_absent(final_index,r):
                    raise ValueError('제외 대상이 보완 데이터셋에 존재합니다.')
            counts['파일 제외·재검증 완료']=len(excluded_rows)
            counts['제외 파일']=len({(r.get('파일경로',''),r['파일명']) for r in excluded_rows})
            existing_rows=[r for r in log_rows if r.get('처리 상태')==EXISTING]
            rules=_array_rules(report_file); scalar_rules=read_string_rules(report_file)
            for r in existing_rows:
                target=Path(r['저장 파일']).resolve()
                # Log paths have already been rewritten to final root; validate staged copy.
                target=staged_root / target.relative_to(final_root)
                parent,key=_locate(_read_json(target),r['프로퍼티']);value=parent[key]
                if not _existing_value_ok(value,parent,key,r,rules,scalar_rules,json.loads(r['보완 전 실제값'])) or value!=json.loads(r['보완 후 실제값']): raise ValueError('기존 보완값 재검증 실패')
            counts['기존 보완값·재검증 완료']=len(existing_rows)
            success += len(excluded_rows)+len(existing_rows)

        if mode == 'csv':
            from dataguard_csv_report_editor import (EXISTING, ABSENT, Resolver, read_rules_only, verify_existing_record, resolved_path)
            _, log_rows = read_csv(log)
            rules,_ = read_rules_only(report_file)
            resolver = Resolver(staged_label); cache = {}; absent_files=set(); existing_count=0; absent_count=0; path_cache={}; resolved_path.cache_clear()
            for i,r in enumerate(log_rows,1):
                if r.get('처리 상태') not in (EXISTING,ABSENT): continue
                if progress and i%5000==0: progress(4, f'기존 보완 상태 재검증 중 · {i:,}/{len(log_rows):,}건')
                raw=r['저장 파일']
                if raw and raw not in path_cache: path_cache[raw]=staged_root / Path(raw).resolve().relative_to(final_root)
                target=path_cache.get(raw)
                if not verify_existing_record(r,resolver,rules,cache,target):
                    raise ValueError('기존 보완 상태 재검증 실패: '+r['파일명'])
                if r['처리 상태']==EXISTING: existing_count+=1
                else:
                    absent_count+=1
                    # Unique physical CSV identity rather than JSON-shaped row IDs.
                    import re
                    name=r['파일명'].replace('\\','/'); proof=json.loads(r['작업목록'])[0]
                    ref=Path(name); stem=re.sub(r'_\d+차$','',ref.stem); stem=re.sub(r'_\d+$','',stem)
                    absent_files.add((proof['그룹'],proof.get('폴더',''),str(ref.parent),stem.casefold()))
            if existing_count!=counts.get('기존 보완값·재검증 완료',0) or absent_count!=counts.get('파일 제외·재검증 완료',0):
                raise ValueError('기존 보완 재검증 건수 불일치')
            counts['제외 파일']=len(absent_files)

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


        manifest = {
            "version": "1.3",
            "approval_audit_sha256": sha256(audit_copy),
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
        if progress: progress(4, "검증 기록 저장 완료 · 최종 데이터셋 폴더 확정 중")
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

    # Do not announce stage-⑤ completion unless the exact published evidence bundle
    # is accessible and passes the same metadata checks used at stage ⑥.
    verify_bundle(report_file, result["csv"])
    return result


def verify_bundle(report_file, verified_csv):
    """Validate the exact stage-⑤ evidence bundle before handing it to stage ⑥."""
    verified_csv = Path(verified_csv).resolve()
    other = verified_csv.parent
    manifest_path = other / MANIFEST_NAME
    inventory_path = other / INVENTORY_NAME
    if not verified_csv.is_file():
        raise ValueError(f"⑤ 수정검증로그가 없습니다: {verified_csv}")
    if other.name != "3.Other_1차":
        raise ValueError(f"⑤ 검증로그는 원래 실행 폴더의 3.Other_1차에서 선택해야 합니다: {other}")
    if not manifest_path.is_file():
        raise ValueError(f"전체데이터셋_검증요약.json 누락: {other}. 같은 실행의 ⑤ 원본 검증로그와 검증요약을 확인하세요. 누락 시 ⑤를 다시 실행하세요. 검증 생략 금지.")
    if not inventory_path.is_file():
        raise ValueError(f"전체파일_검증목록.csv 누락: {other}. ⑤를 다시 실행하세요.")
    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    if manifest.get("version") not in ("1.2", "1.3"):
        raise ValueError("지원하지 않는 전체 데이터셋 검증요약 버전")
    if manifest.get("version") == "1.3":
        approved_copy = other / "승인된_수정계획.csv"
        audit_copy = other / "수정승인이력.json"
        if not approved_copy.is_file() or not audit_copy.is_file():
            raise ValueError(f"⑤ 승인 기록 파일 누락: {other}")
        if sha256(approved_copy) != manifest["plan_sha256"]:
            raise ValueError("승인된 수정계획 변경 감지")
        if sha256(audit_copy) != manifest["approval_audit_sha256"]:
            raise ValueError("수정 승인 이력 변경 감지")
    if sha256(report_file) != manifest["report_sha256"]:
        raise ValueError("⑤ 실행 이후 보완결과서가 변경되었습니다.")
    if verified_csv.name != manifest["verification_log"]:
        raise ValueError("⑤ 검증로그 파일명이 일치하지 않습니다.")
    if sha256(verified_csv) != manifest["verification_log_sha256"]:
        raise ValueError("⑤ 검증로그 변경 감지")
    if sha256(inventory_path) != manifest["inventory_sha256"]:
        raise ValueError("전체 파일 검증목록 변경 감지")
    label = other.parent / "2.라벨링데이터_1차"
    if not label.is_dir():
        raise ValueError(f"⑤ 전체 보완 데이터셋 폴더 누락: {label}")
    if Path(manifest["output_root"]).resolve() != label.resolve():
        raise ValueError("⑤ 검증요약의 데이터셋 경로가 현재 실행 폴더와 다릅니다.")
    return other, manifest


def verify_run(report_file, verified_csv, progress=None):
    """⑥ 실행 직전에 전체 데이터셋 및 로그의 무결성을 다시 확인."""
    other, manifest = verify_bundle(report_file, verified_csv)
    inventory_path = other / INVENTORY_NAME
    label = other.parent / "2.라벨링데이터_1차"

    if progress: progress(1, "보고서·승인 기록·검증로그 확인 완료 · 전체 보완 데이터셋 탐색 중")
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

    for file_no, (rel, path) in enumerate(actual.items(), 1):
        if sha256(path) != expected[rel]["보완본SHA256"]:
            raise ValueError(f"보완본 변경 감지: {rel}")
        if progress and (file_no == 1 or file_no % 50 == 0 or file_no == len(actual)):
            progress(1, f"보완본 무결성 확인 {file_no:,}/{len(actual):,}개 완료 · {rel.name}")

    return other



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
    verification_only_count = 0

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
            if base.get("현재 상태") in (CHECK, ABSENCE):
                verification_only_count += 1
            else:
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
        "non_candidate_plan_rows": held_count + verification_only_count,
        "verification_only_plan_rows": verification_only_count,
        "held_plan_rows": held_count,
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

