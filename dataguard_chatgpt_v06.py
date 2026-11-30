# -*- coding: utf-8 -*-
"""
DataGuard Agent - ChatGPT ⑥ 탭 개선 v0.6

설치:
    python dataguard_chatgpt_v06.py --install

독립 시험:
    python dataguard_chatgpt_v06.py --standalone

필수 패키지:
    pip install gradio openpyxl

원본을 자동 백업하며 기존 ⑥ Gradio 탭을 새 구현으로 교체합니다.
대상 탭을 찾지 못하면 프로젝트 코드를 변경하지 않습니다.
"""
import argparse
import ast
import csv
import re
import shutil
import subprocess
import sys
import tempfile
import uuid
import zipfile
from collections import defaultdict
from datetime import datetime
from pathlib import Path


ROOT = Path(__file__).resolve().parent
OUTROOT = ROOT.parent / "ChatGPT 보완 후 상태"


def norm(value):
    return re.sub(r"[\s_\-·]+", "", str(value or "")).lower()


def filename_only(value):
    return str(value or "").replace("\\", "/").split("/")[-1].strip()


def recommend_name(inspection, draft):
    raw = Path(str(draft or inspection or "사업자료.xlsx")).stem
    all_name = raw + " " + Path(str(inspection or "")).stem
    match = re.search(r"\((\d{3})\)", all_name)
    number = match.group(1) if match else "000"

    text = raw
    for marker in ("보완결과서", "검사결과서"):
        if marker in text:
            text = text.split(marker, 1)[1]
            break
    text = text.strip(" _-")
    text = re.sub(r"^(?:구문정확성|구문적정확성)[_\s-]*", "", text)
    round_match = re.search(r"_(\d+차)(?:_|$)", text)
    round_text = round_match.group(1) if round_match else "1차"
    text = re.sub(r"_\d+차(?:_\d{6,8})?$", "", text)
    text = re.sub(r"_\d{6,8}$", "", text)
    text = re.sub(r"[<>:\"/\\|?*]", "_", text).strip(" _-")
    if not text:
        text = "사업명확인필요"
    date = datetime.now().strftime("%y%m%d")
    return f"({number})오류검증보완_{text}_{round_text}_{date}.py"


def prompt_text(inspection, draft, folder, extra=""):
    suggested = recommend_name(inspection, draft)
    return f"""[DataGuard Agent | TTA 보완결과서 자동 작성]

첨부한 검사결과서, 보완결과서 초안, 구문규칙 및 허용된 실제 라벨링데이터를 근거로 Windows 실행용 Python 코드 전체를 작성해 주세요.

1. 검사결과서 분석
- 모든 시트를 확인하고 데이터그룹 종합 현황의 오류 건수를 파악합니다.
- 파일·구조 오류 목록에서 오류 파일명, 항목 및 상세 내용을 확인합니다.
- 형식 오류 목록에서 파일명, 검사 항목, 검사 규칙, 검사 프로퍼티, 오류 메시지를 확인합니다.

2. 실제 데이터 검증
- 검사결과서 파일명으로 라벨링 폴더를 검색하고 _1차 등 보완차수 접미사를 구별합니다.
- 파일이 있으면 실제값과 구문규칙을 대조합니다.
- 없으면 미발견으로 기록하고 삭제·제외 이력 확인 대상으로 분류합니다.

3. 보완결과서 작성
- 보완 전: 검사결과서에 기록된 오류 상태와 실제 확인값을 구분해 작성합니다.
- 보완 후: 구문규칙에 근거해 구체적인 한국어 수정 내용을 작성합니다.
- 추정값을 만들어내지 않고, 제안 작성만으로 보완 완료 건수를 증가시키지 않습니다.
- 원본 파일 및 기존 Excel의 시트명·행 순서·규칙 원문·서식을 유지합니다.

4. 결과물
- 실행 가능한 단일 Python 파일: {suggested}
- 필수 인자: --inspection, --data-dir, --draft, --output
- 새 보완결과서 Excel과 검토 로그 생성
- 사업별 오류값을 if/elif로 하드코딩하지 않고 실제 문서의 규칙을 사용합니다.

[로컬 입력 경로]
검사결과서: {inspection or '(첨부파일 확인)'}
보완결과서 초안: {draft or '(첨부파일 확인)'}
실제 라벨링데이터: {folder or '(사용자 PC에서 지정)'}

[사업별 추가사항]
{extra.strip() or '없음'}

원본 데이터가 없는 부분은 확인 필요로 표시하고, 코드 일부가 아닌 전체 .py 파일로 제공해 주세요.
"""


def export_txt(content):
    if not str(content or "").strip():
        raise ValueError("먼저 요청 프롬프트를 생성하세요.")
    folder = Path(tempfile.gettempdir()) / "dataguard_prompts"
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / (
        "ChatGPT_요청_프롬프트_"
        + datetime.now().strftime("%Y%m%d_%H%M%S")
        + ".txt"
    )
    path.write_text(content, encoding="utf-8-sig")
    return str(path)


def header_columns(values):
    found = {}
    for index, value in enumerate(values, 1):
        key = norm(value)
        if "파일명" in key or key == "파일이름":
            found.setdefault("file", index)
        elif "검사항목" in key or key == "오류유형":
            found.setdefault("item", index)
        elif "검사규칙" in key or key == "검사기준":
            found.setdefault("rule", index)
        elif "검사프로퍼티" in key or key == "프로퍼티":
            found.setdefault("property", index)
        elif "오류메시지" in key or "오류내용" in key:
            found.setdefault("message", index)
        elif "보완전" in key:
            found.setdefault("before", index)
        elif "보완후" in key:
            found.setdefault("after", index)
        elif key == "비고":
            found.setdefault("notes", index)
    return found


def inspection_errors(path):
    from openpyxl import load_workbook

    wb = load_workbook(path, read_only=True, data_only=True)
    errors = []
    sheet_names = list(wb.sheetnames)
    try:
        for ws in wb.worksheets:
            if "오류" not in ws.title or "목록" not in ws.title:
                continue

            head = {}
            header_row = None
            limit = min(ws.max_row or 20, 20)
            for row_no, values in enumerate(
                ws.iter_rows(min_row=1, max_row=limit, values_only=True), 1
            ):
                candidate = header_columns(values)
                if "file" in candidate and len(candidate) >= 2:
                    head = candidate
                    header_row = row_no
                    break
            if header_row is None:
                continue

            for row_no, values in enumerate(
                ws.iter_rows(
                    min_row=header_row + 1, values_only=True
                ), header_row + 1
            ):
                def cell(key):
                    col = head.get(key, 0)
                    if not col or len(values) < col:
                        return ""
                    return str(values[col - 1] or "").strip()

                file_name = filename_only(cell("file"))
                if not file_name:
                    continue
                errors.append({
                    "sheet": ws.title,
                    "excel_row": row_no,
                    "file": file_name,
                    "item": cell("item"),
                    "rule": cell("rule"),
                    "property": cell("property"),
                    "message": cell("message"),
                })
    finally:
        wb.close()
    return errors, sheet_names


def build_file_index(folder):
    index = defaultdict(list)
    path = Path(folder)
    if not path.is_dir():
        raise FileNotFoundError(f"라벨링 폴더를 찾을 수 없습니다: {folder}")
    for item in path.rglob("*"):
        if item.is_file():
            index[item.name.casefold()].append(item)
    return index


def candidate_names(file_name):
    base = filename_only(file_name)
    name = Path(base)
    stem = re.sub(r"_\d+차$", "", name.stem)
    candidates = [base]
    candidates.append(stem + name.suffix)
    for number in range(1, 11):
        candidates.append(f"{stem}_{number}차{name.suffix}")
    return list(dict.fromkeys(x.casefold() for x in candidates))


def locate(file_name, current, original):
    for source, index in (
        ("최종 보완 폴더", current),
        ("검사 당시 원본 폴더", original),
    ):
        if not index:
            continue
        hits = {}
        for name in candidate_names(file_name):
            for path in index.get(name, []):
                hits[str(path.resolve()).casefold()] = path
        if len(hits) == 1:
            return "발견", str(next(iter(hits.values()))), source
        if len(hits) > 1:
            return "복수 후보", "", source
    return "미발견", "", "선택된 폴더"


def copy_report_with_status(draft, errors, states, destination):
    from openpyxl import load_workbook

    wb = load_workbook(draft)
    updated = 0

    by_file = defaultdict(list)
    for error, state in zip(errors, states):
        by_file[error["file"].casefold()].append((error, state))

    try:
        for ws in wb.worksheets:
            if "보완" not in ws.title or "목록" not in ws.title:
                continue

            header_row = None
            header = {}
            for row_no in range(1, min(ws.max_row, 20) + 1):
                values = [ws.cell(row_no, col).value
                          for col in range(1, min(ws.max_column, 30) + 1)]
                found = header_columns(values)
                if "file" in found and "after" in found:
                    header_row, header = row_no, found
                    break
            if header_row is None:
                continue

            col_file = header["file"]
            col_before = header.get("before")
            col_after = header["after"]
            col_note = header.get("notes")
            used = defaultdict(int)

            for row in range(header_row + 1, ws.max_row + 1):
                name = filename_only(ws.cell(row, col_file).value).casefold()
                options = by_file.get(name, [])
                if not options:
                    continue
                number = used[name]
                if number >= len(options):
                    continue
                error, state = options[number]
                used[name] += 1

                # 대응하는 오류 목록의 종류가 일치하는 행만 변경
                kind = ("형식" if "형식" in error["sheet"] else
                        "구조" if "구조" in error["sheet"] else "파일")
                if kind not in ws.title:
                    continue

                before = (
                    f"검사결과서: {error['item']}; "
                    f"프로퍼티: {error['property']}; "
                    f"검사 규칙: {error['rule']}; "
                    f"오류 메시지: {error['message']}"
                )
                if col_before:
                    ws.cell(row, col_before).value = before

                status = state["status"]
                if status == "미발견":
                    after = (
                        "지정된 라벨링 폴더에서 오류 파일 미발견. "
                        "오류 데이터 삭제·제외 여부 및 이력 확인 필요"
                    )
                elif status == "복수 후보":
                    after = (
                        "동일 오류 파일명에 해당하는 복수 후보 발견. "
                        "원본 식별 후 구문규칙에 따라 보완 필요"
                    )
                else:
                    after = (
                        "실제 라벨링 파일 확인됨. 검사 당시 오류와 "
                        "현재 값을 비교하여 구문규칙에 따른 수정안 확인 필요"
                    )
                ws.cell(row, col_after).value = after
                if col_note:
                    note = ws.cell(row, col_note)
                    old = str(note.value or "").strip()
                    info = (
                        f"파일 확인: {status} / {state['source']} "
                        "(보완 완료 확정 아님)"
                    )
                    if info not in old:
                        note.value = (old + " | " + info).strip(" |")

                updated += 1

            # A열 파일명이 보이지 않는 화면 위치 문제 방지
            ws.sheet_view.topLeftCell = "A1"

        # 기존 집계 건수와 데이터/규칙 시트는 그대로 유지
        wb.save(destination)
    finally:
        wb.close()
    return updated


def collect_materials(inspection, draft, data_dir,
                      original_dir, sample_count, prompt):
    if not inspection or not draft or not data_dir:
        raise ValueError("검사결과서, 보완결과서, 라벨링 폴더를 지정하세요.")

    inspection = Path(inspection)
    draft = Path(draft)
    if not inspection.is_file() or not draft.is_file():
        raise FileNotFoundError("선택한 Excel 파일이 존재하지 않습니다.")

    errors, sheets = inspection_errors(inspection)
    if not errors:
        raise ValueError("검사결과서에서 파일명이 포함된 오류 목록을 찾지 못했습니다.")

    current = build_file_index(data_dir)
    original = {}
    if original_dir and Path(original_dir).is_dir():
        if Path(original_dir).resolve() != Path(data_dir).resolve():
            original = build_file_index(original_dir)

    number_match = re.search(r"\((\d{3})\)", inspection.name)
    number = number_match.group(1) if number_match else "사업"
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    run = OUTROOT / f"{number}_{stamp}_{uuid.uuid4().hex[:6]}"

    a = run / "1_검사결과서"
    b = run / "2_보완결과서"
    c = run / "3_대표_라벨링데이터"
    d = run / "4_검증메타데이터"
    for folder in (a, b, c, d):
        folder.mkdir(parents=True, exist_ok=True)

    shutil.copy2(inspection, a / inspection.name)
    states = []
    grouped = defaultdict(int)
    copied = set()
    limit = int(sample_count or 3)
    total_copied = 0
    results = []

    for error in errors:
        status, path, source = locate(error["file"], current, original)
        state = {"status": status, "path": path, "source": source}
        states.append(state)

        key = (
            error["sheet"], error["item"],
            error["property"], error["rule"]
        )
        selected = "아니오"
        if status == "발견" and grouped[key] < limit and total_copied < 30:
            source_file = Path(path)
            if source_file.stat().st_size <= 10 * 1024 * 1024:
                if str(source_file.resolve()) not in copied:
                    target = c / source_file.name
                    if not target.exists():
                        shutil.copy2(source_file, target)
                        selected = "예"
                        copied.add(str(source_file.resolve()))
                        grouped[key] += 1
                        total_copied += 1

        results.append({
            "시트": error["sheet"],
            "검사행": error["excel_row"],
            "파일명": error["file"],
            "검사항목": error["item"],
            "검사규칙": error["rule"],
            "검사프로퍼티": error["property"],
            "오류메시지": error["message"],
            "검색결과": status,
            "검색출처": source,
            "실제파일경로": path,
            "대표파일복사": selected,
        })

    report = b / draft.name
    updated = copy_report_with_status(draft, errors, states, report)

    with (d / "오류파일_매칭결과.csv").open(
        "w", encoding="utf-8-sig", newline=""
    ) as f:
        writer = csv.DictWriter(f, fieldnames=list(results[0]))
        writer.writeheader()
        writer.writerows(results)

    with (d / "검사결과서_시트목록.txt").open(
        "w", encoding="utf-8"
    ) as f:
        f.write("\n".join(sheets) + "\n")

    (run / "ChatGPT_요청_프롬프트.txt").write_text(
        prompt or prompt_text(str(inspection), str(draft), data_dir),
        encoding="utf-8-sig",
    )
    (run / "업로드_전_보안확인.txt").write_text(
        "회사/TTA의 외부 공유 승인 및 개인정보·기밀정보 검토 후 공유하세요.\n"
        "라벨링 파일 부재는 실제 삭제의 확증이 아닙니다.\n"
        "자동 생성된 보완 후 문구는 완료 판정이 아니라 검토용입니다.\n",
        encoding="utf-8",
    )

    missing = sum(s["status"] == "미발견" for s in states)
    ambiguous = sum(s["status"] == "복수 후보" for s in states)
    message = (
        f"자료 수집 완료\n"
        f"오류 목록 {len(errors)}건 / 대표 파일 {total_copied}개 / "
        f"미발견 {missing}건 / 복수 후보 {ambiguous}건\n"
        f"보완결과서 상태 반영 {updated}행\n"
        f"저장 위치: {run}\n"
        "원본은 수정하지 않았습니다."
    )
    return message, str(run)


def make_share_zip(folder):
    if not folder:
        raise ValueError("먼저 자료 폴더를 생성하세요.")
    root = Path(folder).resolve()
    if not root.is_dir():
        raise FileNotFoundError("자료 폴더가 없습니다.")
    if OUTROOT.resolve() not in root.parents:
        raise ValueError("DataGuard가 생성한 폴더만 압축할 수 있습니다.")
    dest = root.parent / f"{root.name}_공유전검토.zip"
    with zipfile.ZipFile(dest, "w", zipfile.ZIP_DEFLATED) as z:
        for p in root.rglob("*"):
            if p.is_file():
                z.write(p, p.relative_to(root.parent))
    return str(dest)


def choose_local_folder():
    try:
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        result = filedialog.askdirectory(title="라벨링데이터 폴더 선택")
        root.destroy()
        return result or ""
    except Exception as exc:
        raise RuntimeError(
            f"폴더 선택 창을 열지 못했습니다. 경로를 직접 입력하세요: {exc}"
        )


def inspect_py(path):
    if not path:
        raise ValueError("Python 파일을 첨부하세요.")
    source = Path(path).read_text(encoding="utf-8-sig")
    ast.parse(source)
    return source


def save_py(path, proposed):
    if not path:
        raise ValueError("Python 파일을 첨부하세요.")
    source = Path(path).read_text(encoding="utf-8-sig")
    ast.parse(source)
    name = Path(proposed or Path(path).name).name
    if not name.lower().endswith(".py"):
        name += ".py"
    if re.search(r'[<>:"/\\|?*]', name):
        raise ValueError("파일명에 사용할 수 없는 문자가 있습니다.")
    folder = ROOT / "chatgpt_verified_scripts"
    folder.mkdir(parents=True, exist_ok=True)
    target = folder / name
    if target.exists():
        target = folder / (target.stem + "_"
                           + datetime.now().strftime("%H%M%S") + ".py")
    target.write_text(source, encoding="utf-8")
    return str(target)


def execute_checked_py(path, inspection, draft, data_dir, approved):
    if not approved:
        raise PermissionError("실행 전 코드와 파일 접근을 검토하고 승인하세요.")
    if not path or not inspection or not draft or not data_dir:
        raise ValueError("실행 파일 및 세 가지 입력 자료가 필요합니다.")
    source = Path(path).read_text(encoding="utf-8-sig")
    ast.parse(source)
    dest_dir = ROOT / "DataGuard_outputs"
    dest_dir.mkdir(exist_ok=True)
    output = dest_dir / (
        "보완결과서_검토_" +
        datetime.now().strftime("%Y%m%d_%H%M%S_%f") + ".xlsx"
    )
    cmd = [
        sys.executable, str(path),
        "--inspection", str(inspection),
        "--data-dir", str(data_dir),
        "--draft", str(draft),
        "--output", str(output)
    ]
    result = subprocess.run(
        cmd, shell=False, capture_output=True,
        text=True, timeout=120, cwd=str(ROOT)
    )
    log = ((result.stdout or "") + "\n" + (result.stderr or ""))[-12000:]
    if result.returncode != 0:
        return f"실행 실패 (exit {result.returncode})\n{log}", None
    if not output.is_file():
        return "실행은 종료됐지만 출력 Excel이 생성되지 않았습니다.\n" + log, None
    return f"실행 완료: {output}\n{log}", str(output)


def build_v06_tab():
    import gradio as gr

    gr.Markdown(
        "### ChatGPT 맞춤 스크립트 · v0.6\n"
        "검사결과서와 보완결과서, 실제 라벨링 폴더를 지정하여 "
        "요청문과 전달용 자료를 생성합니다. "
        "**ChatGPT API와 직접 연결되지 않으며 자동 업로드하지 않습니다.**"
    )

    inspection = gr.File(
        label="1. TTA 검사결과서 Excel",
        file_types=[".xlsx"], type="filepath"
    )
    draft = gr.File(
        label="2. 보완결과서 초안 Excel",
        file_types=[".xlsx"], type="filepath"
    )
    data_dir = gr.Textbox(
        label="3. 실제 라벨링데이터 폴더 경로",
        placeholder=r"C:\Users\USER\Desktop\...\2.라벨링데이터_1차"
    )
    browse_data = gr.Button("라벨링 폴더 선택")
    browse_data.click(
        choose_local_folder, outputs=[data_dir]
    )

    extra = gr.Textbox(
        label="사업별 추가 요청사항 (선택)",
        lines=2,
        placeholder="예: 특정 JSON 내부 키 구분이 필요"
    )
    proposed = gr.Textbox(
        label="권장 Python 파일명",
        interactive=False
    )
    build_prompt = gr.Button(
        "ChatGPT 요청 프롬프트 만들기",
        variant="primary"
    )
    prompt = gr.Textbox(
        label="ChatGPT에 복사할 요청문",
        lines=16
    )
    build_prompt.click(
        fn=lambda a, b, c, d: (
            prompt_text(a, b, c, d), recommend_name(a, b)
        ),
        inputs=[inspection, draft, data_dir, extra],
        outputs=[prompt, proposed]
    )

    download_prompt = gr.Button(
        "ChatGPT 요청 프롬프트 TXT 다운로드"
    )
    txt_file = gr.File(
        label="요청 프롬프트 .txt",
        interactive=False
    )
    download_prompt.click(
        export_txt, inputs=[prompt], outputs=[txt_file]
    )

    gr.Markdown("### ChatGPT 전달용 자료 폴더 자동 생성")
    original_dir = gr.Textbox(
        label="검사 당시 원본 라벨링 폴더 (선택)",
        placeholder="최종 보완 폴더에 오류 파일이 없을 때 추가 검색"
    )
    browse_original = gr.Button("원본 폴더 선택")
    browse_original.click(
        choose_local_folder, outputs=[original_dir]
    )
    sample_count = gr.Dropdown(
        choices=[2, 3], value=3,
        label="대표 오류 유형별 수집 개수"
    )
    collect_button = gr.Button(
        "ChatGPT 전달용 자료 폴더 생성",
        variant="primary"
    )
    collect_status = gr.Textbox(
        label="자료 수집 결과", lines=6
    )
    output_folder = gr.Textbox(
        label="생성된 자료 폴더"
    )

    def collect_safe(a, b, c, d, e, f):
        try:
            return collect_materials(a, b, c, d, e, f)
        except Exception as exc:
            return f"자료 수집 실패: {type(exc).__name__}: {exc}", ""

    collect_button.click(
        collect_safe,
        inputs=[
            inspection, draft, data_dir,
            original_dir, sample_count, prompt
        ],
        outputs=[collect_status, output_folder]
    )

    gr.Markdown(
        "회사·TTA의 외부 공유 승인을 확인한 후에만 "
        "다음 ZIP을 전달하세요."
    )
    zip_button = gr.Button("전달용 ZIP 생성 (보안검토 후)")
    zip_file = gr.File(
        label="검토용 ZIP",
        interactive=False
    )
    zip_button.click(
        make_share_zip, inputs=[output_folder], outputs=[zip_file]
    )

    gr.Markdown("### ChatGPT가 작성한 .py 첨부 및 검토")
    py_file = gr.File(
        label="ChatGPT에서 받은 Python 파일 (.py)",
        file_types=[".py"], type="filepath"
    )
    preview_button = gr.Button("코드 내용 확인")
    preview = gr.Textbox(
        label="Python 코드 미리보기",
        lines=18, max_lines=25
    )
    preview_button.click(
        inspect_py, inputs=[py_file], outputs=[preview]
    )

    save_button = gr.Button("확인한 .py 로컬 보관")
    saved_file = gr.Textbox(label="저장된 Python 경로")
    save_button.click(
        save_py,
        inputs=[py_file, proposed],
        outputs=[saved_file]
    )

    gr.Markdown(
        "### 선택: 검토 완료한 Python 코드 로컬 실행\n"
        "외부 코드를 실행하기 전에 내용을 반드시 검토하세요. "
        "이 기능은 완전한 샌드박스가 아닙니다."
    )
    approval = gr.Checkbox(
        label="코드와 파일 접근을 검토했고 로컬 실행을 승인합니다.",
        value=False
    )
    run_button = gr.Button("검토 완료한 .py 실행")
    execution_log = gr.Textbox(
        label="실행 로그", lines=7
    )
    result_xlsx = gr.File(
        label="새로 생성된 보완결과서 Excel",
        interactive=False
    )
    run_button.click(
        execute_checked_py,
        inputs=[
            py_file, inspection, draft,
            data_dir, approval
        ],
        outputs=[execution_log, result_xlsx]
    )


def install_in_project():
    sources = [
        ROOT / "dataguard_gradio_ui.py",
        ROOT / "chatgpt_script_bridge.py",
    ]
    sources.extend(
        p for p in ROOT.glob("*.py")
        if p.name not in (
            "dataguard_gradio_ui.py",
            "chatgpt_script_bridge.py",
            Path(__file__).name
        )
    )

    found = []
    for path in sources:
        if not path.is_file():
            continue
        try:
            source = path.read_text(encoding="utf-8-sig")
            tree = ast.parse(source)
        except Exception:
            continue
        for node in ast.walk(tree):
            if not isinstance(node, ast.With):
                continue
            if not node.body or not node.items:
                continue
            expr = ast.get_source_segment(
                source, node.items[0].context_expr
            ) or ""
            if (
                "ChatGPT" in expr
                and ("Tab" in expr or "tab" in expr)
                and ("맞춤" in expr or "⑥" in expr)
            ):
                found.append((path, source, node))

    if not found:
        print(
            "[설치 보류] 기존 ⑥ 탭 위치를 자동 확인하지 못했습니다.\n"
            "프로젝트 파일을 변경하지 않았습니다.\n"
            "python dataguard_chatgpt_v06.py --standalone\n"
            "명령으로 별도 화면을 시험할 수 있습니다."
        )
        return 1

    # 동일한 ⑥ 탭이 복수 발견되면 임의로 선택하지 않습니다.
    if len(found) != 1:
        print(
            f"[설치 보류] ChatGPT 탭 후보가 {len(found)}곳입니다. "
            "프로젝트 파일을 변경하지 않았습니다."
        )
        for path, _, node in found:
            print(f"  {path.name}: {node.lineno}행")
        return 1

    path, source, node = found[0]
    if "build_v06_tab()" in ast.get_source_segment(source, node):
        print("[확인] 이미 v0.6 탭이 설치되어 있습니다.")
        return 0

    if node.body[0].lineno <= node.lineno:
        print("[설치 보류] 한 줄로 작성된 Tab 블록입니다.")
        return 1

    lines = source.splitlines(keepends=True)
    start = node.body[0].lineno - 1
    end = node.end_lineno
    indent = " " * node.body[0].col_offset
    inserted = [
        indent + "from dataguard_chatgpt_v06 import build_v06_tab\n",
        indent + "build_v06_tab()\n"
    ]
    new_source = "".join(lines[:start] + inserted + lines[end:])

    # 문법 검사 통과 전에는 원본 파일을 변경하지 않습니다.
    compile(new_source, str(path), "exec")

    backup_dir = ROOT / ".dataguard_v06_backups"
    backup_dir.mkdir(exist_ok=True)
    backup = backup_dir / (
        path.name + "."
        + datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        + ".bak"
    )
    shutil.copy2(path, backup)
    try:
        path.write_text(new_source, encoding="utf-8")
        compile(path.read_text(encoding="utf-8"), str(path), "exec")
    except Exception:
        shutil.copy2(backup, path)
        raise

    print(f"[설치 완료] {path}")
    print(f"[원본 백업] {backup}")
    print("이제 기존 Gradio 서버를 완전히 종료하고 다시 시작하세요.")
    return 0


def standalone():
    import gradio as gr
    with gr.Blocks(title="DataGuard ⑥ ChatGPT 맞춤 스크립트") as app:
        build_v06_tab()
    app.launch(inbrowser=True)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument(
        "--install", action="store_true",
        help="기존 프로젝트의 ⑥ 탭을 백업 후 교체"
    )
    parser.add_argument(
        "--standalone", action="store_true",
        help="기존 프로젝트를 수정하지 않고 독립 실행"
    )
    args = parser.parse_args()
    if args.install:
        raise SystemExit(install_in_project())
    if args.standalone:
        standalone()
        return
    parser.print_help()


if __name__ == "__main__":
    main()
