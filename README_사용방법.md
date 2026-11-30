# DataGuard Agent — ChatGPT 맞춤 Python 스크립트 탭

## 무엇을 하는 기능인가요?

기존 DataGuard Agent **①~⑤ 화면은 그대로** 두고 **⑥ ChatGPT 맞춤 스크립트** 탭을 추가합니다.

1. TTA **검사결과서 Excel**, **실제 라벨링데이터 폴더**, 기존 **보완결과서 Excel(③ 초안)**을 지정합니다.
2. **ChatGPT 요청 프롬프트 만들기** → 내용을 복사해 ChatGPT 대화에 붙여넣습니다.
3. ChatGPT에서 작업별로 작성한 **완성된 `.py`**를 받습니다. ChatGPT가 실제 파일 내용을 읽으려면 회사 정책이 허용하는 자료 또는 비식별 샘플이 필요합니다. 로컬 경로 텍스트만으로 파일이 열리지는 않습니다.
4. DataGuard에서 **`.py` 첨부 → 코드 내용 확인 → 로컬 보관**합니다.
5. 원하는 경우 **회사 정책 승인, 원본 백업, 코드 전체 검토 후** 체크박스를 선택해 `검토 완료한 .py 실행`을 누릅니다. **업로드만으로 코드는 실행되지 않습니다.**
6. 별도 생성된 `.xlsx`를 검토합니다. 보완 후 **제안**은 실제 보완 완료로 간주하지 않습니다.

## 설치 — Windows PowerShell

**현재 DataGuard의 루트 폴더**에 `install_chatgpt_script_tab.py`, `chatgpt_script_bridge.py` 두 파일과 이 안내서를 복사합니다. 반드시 프로젝트의 `dataguard_gradio_ui.py`와 같은 위치여야 합니다.

```powershell
Set-Location "C:\Users\USER\Desktop\최가윤\data-guard-agent"
Test-Path .\install_chatgpt_script_tab.py
python .\install_chatgpt_script_tab.py
python .\dataguard_gradio_ui.py
```

설치 전 실행 중인 Gradio를 `Ctrl + C`로 종료하세요. 정상 설치 시 기존 UI는 `.dataguard_backups/`에 백업합니다. 기존 ①~⑤ 코드는 그대로 유지됩니다.

## ChatGPT가 작성해 줄 `.py` 실행 규약

Gradio 실행 버튼을 이용하려면 **스크립트가 아래 4개 인자를 받아야 합니다**.

```powershell
python .\맞춤검증.py `
  --inspection "C:\검사결과서.xlsx" `
  --data-dir "C:\라벨링데이터" `
  --draft "C:\보완결과서_초안.xlsx" `
  --output "C:\새로운_보완결과서.xlsx"
```

- 반드시 `argparse`로 위 인자를 받습니다.
- JSON, JSONL, TXT, CSV 등을 오류 파일명과 검사결과서의 규칙에 따라 파싱합니다. 사용자에게 별도 검증기를 선택하라고 요구하지 않습니다.
- 기존 검사결과서·라벨링 데이터·보완결과서 원본을 수정·삭제하지 않고, **지정된 출력 경로**에 새 Excel을 생성합니다.
- ③에서 자동 작성된 임의 템플릿은 실제값 검증 결과를 대신하지 않습니다.
- 파일이 없거나 수정안이 불확실하면 근거와 확인 필요 사유를 기록합니다.
- Excel 내부의 규칙 원문, 기존 서식, 오류 행 순서가 유지되어야 합니다.

## 보안과 운영 주의사항

- **이 기능은 ChatGPT/OpenAI API를 직접 호출하지 않습니다.** ChatGPT 사용은 사용자가 별도로 수행합니다.
- 검사결과서와 라벨링 원본 등 사내 자료를 외부에 업로드하기 전에 TTA·회사 정보보안 규정을 확인하세요. 승인되지 않은 자료는 비식별 샘플로 대체하세요.
- **임의 Python 코드는 완전하게 샌드박스화할 수 없습니다.** 코드 미리보기와 단순 위험 함수 탐지는 안전성을 보증하지 않습니다. 원본 파일은 별도로 백업하세요.
- 실행 버튼은 사용자가 코드 미리보기 및 동의 체크를 마친 뒤에만 작동합니다.
- 실행 결과는 `local_runs/chatgpt_scripts/` 아래에 기록되며 GitHub 업로드 제외 대상으로 `.gitignore`에 설정합니다.
- 본체 ⑤ 단계에 자동 연결되는 것이 아니라 **실행 결과 Excel을 별도로 다운로드**하는 선택 기능입니다.
- 외부 작성 `.py`를 TTA에 공유할 때는 실제 경로, 회사 데이터, 개인정보, 키 값, 외부 호출 코드가 없는지 검토해야 합니다.

## 제거(원복)

`dataguard_gradio_ui.py`를 `.dataguard_backups/chatgpt_tab_.../dataguard_gradio_ui.py`로 복구하면 됩니다. 기존 스크립트와 Rule KB에는 영향을 주지 않습니다.
