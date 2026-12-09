# DataGuard

**TTA AI 학습데이터 구문 정확성 검증 및 보완 자동화 시스템**  
*AI Training Data Syntax Validation & Remediation Automation*

![Python](https://img.shields.io/badge/Python-3776AB?logo=python&logoColor=white)
![Gradio](https://img.shields.io/badge/Gradio-F97316?logo=gradio&logoColor=white)
![Rule--based](https://img.shields.io/badge/Rule--based-Validation-2563EB)
![Plugin--Architecture](https://img.shields.io/badge/Plugin--Architecture-Modular-7C3AED)
![HITL](https://img.shields.io/badge/Human--in--the--Loop-Approval-15803D)
![Platform](https://img.shields.io/badge/Platform-Windows-64748B)

> **개발 현황 · 2026.12.09**  
> 검사결과서 등록부터 실제 데이터 보완, 재검증 및 최종 Excel 생성까지 연결한 로컬 실행형 업무 자동화 PoC입니다.  
> 기존 사업별 독립 Python 코드 생성 방식에서 **공통 엔진(Common Engine)**과 **데이터별 특화 검증 플러그인(Validation Plugin)**을 분리한 모듈형 아키텍처로 전환했습니다. 다양한 SW 디자인 패턴과 설계 원칙을 적용해 코드 재사용성, 유지보수성 및 확장성을 개선했으며, **Rule-based Validation**과 **Human-in-the-Loop(HITL)**을 중심으로 동작합니다.  
> 생성형 AI(ChatGPT / Gemini 등)는 데이터별 특화 검증 코드 생성과 오류 분석·제안을 보조하며, **별도의 LLM API 호출이나 자율 Multi-Agent 실행은 현재 운영 흐름에 포함하지 않습니다.**

<img width="1042" height="571" alt="image" src="https://github.com/user-attachments/assets/10c26960-9714-4425-b65f-0eddd9101471" />

> **사용 매뉴얼 · PoC 시연** <br>
> https://drive.google.com/drive/folders/1fevNCOD5j04n_Ej2G3ktTHdsd7Mj_BDX?usp=sharing

---

## 1. 프로젝트 개요

AI 학습데이터 품질검증 업무에서는 사업마다 다른 구문규칙과 데이터 구조를 바탕으로 검사결과서의 오류 목록을 확인하고, 실제 라벨링데이터를 대조한 뒤 보완결과서를 작성해야 합니다.

DataGuard는 이러한 반복 작업을 하나의 워크플로로 연결하여 **업무 처리 시간 단축, 보완결과의 일관성 확보, 원본 데이터 보존 및 검증 근거 추적**을 목표로 합니다.

### Problem & Solution

| 기존 업무의 어려움 | DataGuard의 접근 방식 |
| --- | --- |
| 사업별로 상이한 구문규칙과 파일 구조 | 사업별 Rule Knowledge Base 및 데이터 유형별 검증 모듈 |
| 검사결과서와 실제 데이터의 반복 대조 | 파일·행·프로퍼티 매칭 및 오류 잔존 여부 확인 |
| 사업별 공통 Python 코드의 반복 생성 | Common Engine 기반 공통 실행 로직 재사용 |
| 신규 데이터 유형에 대한 확장 부담 | Plugin Architecture 기반 특화 검증 모듈 연계 |
| LLM 출력 문구 및 판단의 편차 | 표준 Plugin Interface 및 Dynamic Output Policy Engine |
| 이미 보완된 데이터의 불필요한 재수정 | 기존 보완 상태와 실제 수정 후보 분리 |
| 수정 결과 및 완료 건수의 수동 집계 | 재검증 근거에 기반한 최종 Excel 반영 |
| 대용량 Excel 생성 및 반복 파일 관리 | 생성 엔진 최적화, 진행률 표시, 자동 보관 |

### Core Features

- **Rule-based Data Validation:** 구문규칙 기반 검증 및 실제 데이터 재검증
- **Common Engine & Validation Plugins:** 공통 실행 엔진과 데이터별 특화 검증 모듈 분리
- **Software Design Patterns:** 템플릿 메서드 원리, Strategy, Adapter 및 SoC·OCP·DRY 등 설계 원칙 적용
- **Generative AI-assisted Code Generation:** 요청 프롬프트 TXT·대표 자료 ZIP 생성 및 특화 검증 코드 작성 보조
- **Human-in-the-Loop Approval:** 수정 후보 개별·일괄 승인 및 영향 범위 검토
- **Dynamic Output Policy:** 상태 코드 기반 표준 문구 및 동적 값 반영
- **Dataset Integrity Verification:** SHA-256 해시, 검증로그, 전체 데이터셋 생성 및 원본 보존
- **Automated Excel Reporting:** 초안·검토본·최종 Excel 자동 생성 및 보관

---

## 2. 전체 업무 프로세스

```mermaid
flowchart TD
    A["① 검사결과서 등록"] --> B["② 규칙 일치 여부 확인"]
    B -. "불일치 시 확인 요청" .-> M["TTA 문의 메시지 생성"]
    B --> C["③ 보완결과서 초안 생성"]
    C --> D["④ 요청 프롬프트 TXT 및 ZIP 생성"]
    D -. "사용자 수동 요청" .-> AI["ChatGPT / Gemini"]
    AI --> PL["데이터별 특화 검증 Plugin"]
    PL --> E["코드 검토 및 실행 승인"]
    E --> CORE["Common Engine v1"]
    CORE --> F["Rule Engine · Dynamic Output Policy"]
    F --> G["⑤ 실제 데이터 연결 및 수정계획 생성"]
    G --> H{"오류 상태 분류"}
    H -->|기존 보완 또는 확인된 제외| I["재검증 전용"]
    H -->|잔존 오류| J["수정 후보 · HITL 승인"]
    H -->|불명확 또는 미승인| K["보류"]
    I --> L["전체 보완 데이터셋 생성 및 재검증"]
    J --> L
    K --> L
    L --> N["⑥ 보완 전후 Excel 최종 반영"]
```

②의 규칙 비교는 읽기 전용이며, ③ 초안을 생성하기 위한 규칙 승인 절차가 아닙니다. 불일치 규칙은 담당 기관의 확인을 거쳐 적용해야 하며, ⑤의 실제 수정 승인 절차는 별도로 유지됩니다.

---

## 3. 주요 기능

| 단계 | 기능 | 주요 구현 내용 |
| :---: | --- | --- |
| **①** | 검사결과서 등록 | Excel에서 사업·데이터 그룹·구문규칙 추출, 규칙 사전 누적 및 갱신, 현재 등록 사업 중심의 화면 갱신 |
| **②** | 규칙 일치 여부 확인 | 구축기업 구문규칙과 검사 구문규칙의 셀 값 비교, 기존·신규 사업별 불일치 내역 조회, Monday.com / TTA 확인 요청 메시지 생성 및 복사 |
| **③** | 보완결과서 생성 | 데이터 그룹별 규칙 시트 및 오류 목록 이관, 표준양식 기반 초안 생성, 단계별 처리 시간 기록, 바탕화면 자동 보관 |
| **④** | AI 특화 검증 코드 및 공통 엔진 실행 | 요청 프롬프트 TXT·대표 오류 자료·매핑표·ZIP 생성, 생성형 AI 연계(ChatGPT/Gemini), 특화 검증 플러그인 연계, 코드 정적 검토·실행 승인, 공통 엔진 기반 검증 및 결과서 생성, 출력 문구 표준화 |
| **⑤** | 실제 데이터 연결 및 수정 | 오류 잔존 여부 판정, 수정계획 생성, 일괄·개별 승인, CSV·JSON 지원 범위 내 실제 수정, 정상·보류 데이터 포함 전체 보완 데이터셋 생성 및 재검증 |
| **⑥** | 보완 전후 Excel 최종 반영 | 승인 계획·검증로그·수정본 무결성 확인, 재검증 성공 건만 보완 상태 및 종합 현황에 반영, 최종 Excel 자동 보관 |

### 사용자 편의 기능

- **실시간 진행 표시:** 초안 생성, 자료 수집, Python 실행, 수정계획 생성, 실제 수정 및 최종 Excel 생성에 공통 진행 UI 적용
- **경과시간 및 처리 상태:** 작업 단계, 현재 처리 파일·행 수(지원 경로), 실행 로그 표시 *(단계 진행률은 실제 전체 오류행 처리 비율이나 남은 시간 예측과 다름)*
- **자동 저장 및 폴더 열기:** 초안·특화 검증 Python 코드·검토본·최종본을 구분해 자동 보관하고 Windows 파일 탐색기 버튼으로 즉시 확인
- **입력 검증:** 파일 누락, 만료된 임시 경로, 사업번호 불일치 등 무효 입력 차단
- **수정 승인:** 수정 후보별 개별 승인 및 일괄 승인 기능

---

## 4. 시스템 아키텍처

### 4.1 Overall Architecture

```mermaid
flowchart TD
    UI["Gradio UI · 6-Step Workflow"]
    UI --> KB["Rule Knowledge Base"]
    UI --> BR["Generative AI Bridge"]

    BR -. "Prompt TXT + ZIP" .-> AI["ChatGPT / Gemini"]
    AI -. "Specialized Python Code" .-> CONTRACT["Standard Plugin Interface"]
    CONTRACT --> GATE["Static Code Review & Approval"]

    subgraph CE["Common Engine v1"]
        READER["Inspection Report Parser"]
        RESOLVER["File Resolver & Data Loader"]
        CONTROL["Validation Execution Controller"]
        WRITER["Report & Log Generator"]

        READER --> RESOLVER
        RESOLVER --> CONTROL
        CONTROL --> WRITER
    end

    KB --> READER
    GATE --> CONTROL

    subgraph VE["Data-specific Validation Layer"]
        CSV["CSV Adapter & Validator"]
        JSON["JSON Adapter & Validator"]
        EXT["Future Data Plugins"]
    end

    CONTROL <--> CSV
    CONTROL <--> JSON
    CONTROL -.-> EXT

    WRITER --> POLICY["Stage 4 Output Gate"]
    POLICY --> PLAN["Remediation Plan"]
    PLAN --> HITL["Human-in-the-Loop"]
    HITL --> VERIFY["Dataset Verification"]
    VERIFY --> OUT["Dynamic Output Policy"]
    OUT --> REPORT["Final Excel Reporting"]
```

### 4.2 Common Engine & Plugin-based Architecture

기존에는 사업별로 검사결과서 분석, 파일 탐색, 데이터 검증, Excel 결과서 생성 등 전체 Python 코드를 생성형 AI를 통해 작성했습니다.  
CSV 기반 기후 데이터와 JSON 기반 음성 라벨링데이터의 Python 코드를 비교 분석하여, 데이터 구조는 서로 다르지만 전체 실행 프로세스와 결과 처리 방식에는 공통된 로직이 존재함을 확인했습니다. 이를 바탕으로 공통 실행 엔진과 데이터별 특화 검증 모듈을 분리하고, 표준 인터페이스를 통해 연계하는 **Plugin-based Modular Architecture**를 구축했습니다.

| 구성 요소 | 주요 역할 |
| --- | --- |
| **Common Engine** | 검사결과서 분석, 구문규칙 추출, 파일 탐색 및 매칭, 실행 제어 |
| **Validation Plugin** | 데이터별 특화 구조 검증, 규칙 대조 및 보완 방법 제안 |
| **Data Adapter** | CSV 행 단위 및 JSON 파일 단위 데이터를 공통 인터페이스로 제공 |
| **Plugin Interface** | 특화 검증 함수의 표준 입력·출력 계약 관리 |
| **Generative AI Bridge** | 맞춤 프롬프트 및 대표 자료 생성, 생성 코드 검토 및 실행 연계 |
| **Output Policy Engine** | 검증 상태 판정 및 동적 표준 출력 문구 관리 |
| **Reporting Engine** | Excel 보완결과서, 검증로그 및 검증요약 생성 |

#### Before & After

| 비교 항목 | Before | After |
| --- | --- | --- |
| 시스템 구조 | 사업별 독립 스크립트 | Common Engine + Validation Plugin |
| AI 코드 생성 범위 | 전체 Python 프로그램 | 데이터별 특화 검증 함수 |
| 공통 실행 로직 | 사업별 반복 생성 | 공통 엔진 내부 재사용 |
| 데이터별 검증 | 독립 프로그램에 포함 | 특화 플러그인으로 분리 |
| 유지보수 | 사업별 개별 코드 수정 | 공통 엔진 중심 관리 |
| 신규 사업 대응 | 전체 프로그램 신규 생성 | 지원 범위 내 특화 검증 모듈 추가 |
| 실행 방식 | 독립 Python 실행 | 표준 Plugin Interface 연계 |
| 사용자 승인 | HITL | HITL 유지 |
| 별도 LLM API | 미사용 | 미사용 |

> 기존 독립 Python 스크립트 실행 방식도 하위 호환성을 고려하여 유지했습니다.

### 4.3 Software Design Patterns & Principles

공통 엔진과 데이터별 특화 검증 모듈을 분리하는 과정에서 소프트웨어 디자인 패턴 및 설계 원칙을 적용했습니다.

| 디자인 패턴 | DataGuard 적용 방식 | 기대 효과 |
| --- | --- | --- |
| **Template Method Pattern** | 공통 실행 흐름은 엔진에서 관리하고 데이터별 검증 단계만 교체하는 설계 방식 *(상속 기반 구현이라기보다 공통 파이프라인과 교체 가능한 검증 단계 원리 적용)* | 실행 흐름 표준화 |
| **Strategy Pattern** | 사업별 데이터 구조와 검사 규칙에 따른 검증 전략 분리 | 검증 로직 교체 및 확장 |
| **Adapter Pattern** | CSV와 JSON의 서로 다른 데이터 접근 방식을 표준 인터페이스로 연결 | 데이터 유형 간 호환성 |

| 설계 원칙 | DataGuard 적용 방식 |
| --- | --- |
| **Plugin Architecture** | 외부 생성형 AI가 작성한 특화 검증 모듈을 공통 엔진과 연계 |
| **Separation of Concerns (SoC)** | 데이터 접근, 검증, 실행 제어, 출력 정책 및 보고서 생성의 책임 분리 |
| **Open-Closed Principle (OCP)** | 지원되는 인터페이스 범위에서 기존 엔진 변경을 최소화하고 신규 플러그인으로 확장 |
| **High Cohesion & Low Coupling** | 각 모듈의 역할을 명확하게 정의하고 모듈 간 의존성을 최소화 |
| **DRY (Don't Repeat Yourself)** | 반복적인 공통 실행 코드의 중복 제거 및 재사용 |

### 4.4 Standard Plugin Interface v1

생성형 AI가 작성하는 특화 검증 코드는 표준화된 계약을 준수해야 합니다.

```python
DATAGUARD_PLUGIN_VERSION = 1
PROJECT_ID = "007"
MAPPING_MODE = "csv_row"


def propose(entry, rules, data):
    # Data-specific validation logic
    return {
        "action": "hold",
        "detail": "Validation evidence",
        "current": "Current value",
    }
```

| 인터페이스 항목 | 설명 |
| --- | --- |
| `DATAGUARD_PLUGIN_VERSION` | 플러그인 계약 버전 |
| `PROJECT_ID` | 사업 식별자 |
| `MAPPING_MODE` | 데이터 매핑 방식 |
| `entry` | 검사결과서에서 추출한 오류 정보 |
| `rules` | 해당 그룹의 검사 구문규칙 |
| `data` | 공통 엔진에서 전달한 실제 데이터 |
| `action` | 검증 판정 및 수정 제안 유형 |
| `detail` | 검증 근거 |
| `current` | 실제 확인값 |
| `old`, `new` | 명확한 수정 후보의 기존값 및 목표값 |

#### Supported Actions

| Action | 역할 |
| --- | --- |
| `hold` | 불명확하거나 지원하지 않는 오류의 보류 |
| `existing` | 기존 오류 미재현 확인 |
| `value` | 명확한 값 변경 제안 |
| `rename_column` | CSV 컬럼명 변경 제안 |
| `remove_column` | 검증 근거가 명확한 CSV 컬럼 제거 제안 |

> 플러그인은 **검증 및 수정 제안만 수행**합니다. 파일 I/O, 실제 데이터 수정, 파일 삭제, 네트워크 호출, Excel 편집 등은 플러그인의 책임 범위에 포함하지 않으며, 실제 수정은 ⑤단계에서 담당자 승인 및 재검증을 거쳐 수행합니다.

### 4.5 Generative AI-assisted Validation

생성형 AI의 역할을 전체 Python 프로그램 생성에서 **데이터별 특화 검증 로직 생성**으로 재정립했습니다.

```mermaid
flowchart LR
    A["Prompt TXT"] --> AI["ChatGPT / Gemini"]
    B["Representative Samples ZIP"] --> AI
    AI --> C["Validation Plugin .py"]
    C --> D["Contract & Static Code Review"]
    D --> E["User Approval"]
    E --> F["Common Engine"]
    F --> G["Validation Report"]
```

기존 사용자 이용 방식은 그대로 유지됩니다.

1. DataGuard에서 요청 프롬프트 TXT 생성
2. 검사결과서·보완결과서 초안·대표 오류 자료·매핑표를 포함한 ZIP 생성
3. 공유 승인을 받은 자료를 생성형 AI(ChatGPT / Gemini 등)에 직접 첨부
4. 자연어 명령어로 Python 코드 작성 요청 *(예: `첨부파일 읽고 파이썬 코드 작성해줘.` — 특화 검증 코드 작성 규격은 요청 프롬프트 TXT에 포함)*
5. 생성된 특화 검증 코드를 DataGuard에 첨부
6. 플러그인 계약 및 위험 함수 검사 후 로컬 실행

이를 통해 공통 코드의 반복 생성 제거, AI 코드 생성 시간 단축 및 코드 검토 부담 감소를 목표로 하며, 별도의 LLM API 호출 없이 기존 구독형 생성형 AI 활용 방식을 유지할 수 있습니다.

### 4.6 Rule Knowledge Base

검사결과서에서 사업별·그룹별 검사 규칙을 추출하고 규칙 사전을 관리합니다. 구축기업 규칙과 검사 규칙의 비교는 셀 값 기준이며, 서식 차이나 규칙의 의미적 동등성까지 판정하는 기능은 아닙니다.  
지원 사업(현재 기본 분기: 007·013·017)은 ④ 결과서에 대해 원본 초안의 규칙과 실제 데이터를 다시 대조하는 출력 통제 단계를 거치며, 지원하지 않는 제약이나 불명확한 수정값은 보류합니다.

### 4.7 Dynamic Output Policy Engine v1.2

**표준화의 대상은 문장 형식이며, 기존값과 목표값은 실제 검증 근거에서 동적으로 반영합니다.**

| 상태 코드 | 최종 출력 방식 (검증 성공 시) |
| --- | --- |
| `ALREADY_CORRECTED` | 기존 보완 상태 확인 · 해당 오류 미잔존 (재검증 완료) *(확인된 컬럼명·현재값·배열 요소 수 등 동적 정보 포함 가능)* |
| `FILE_EXCLUDED` | 기존 삭제·제외 간주 (실제 파일 부재 재검증 완료) |
| `VALUE_MODIFIED` | `"기존값" → "목표값" 수정 및 재검증 완료` |
| `COLUMN_REMOVED` | `"컬럼명" 컬럼 제거 및 재검증 완료` |
| `COLUMN_RENAMED` | `"기존 컬럼명" → "목표 컬럼명" 컬럼명 변경 및 재검증 완료` |
| `REVIEW_REQUIRED` | 확인 필요 (미적용 · 재검증 미완료) |

검사 규칙에서 유일한 수정 목표가 확정되는 경우, ④에는 `"기존값" → "목표값" 수정 필요 (미적용)`을 작성하고, 실제 수정과 재검증을 통과한 ⑥에서만 완료 표현을 사용합니다. ④에서 이미 오류가 없는 것으로 확인된 데이터도 현재 확인 상태와 최종 완료 상태를 구분합니다.

### 4.8 공통 보완·삭제·제외 판정 정책

| 실제 데이터 상태 | 처리 원칙 |
| --- | --- |
| 기존 오류가 잔존하고 수정 목표가 명확함 | 수정 후보 → 담당자 승인 → 수정 및 재검증 |
| 기존 오류가 이미 해소됨 | 추가 수정 없이 현재 상태 재검증 |
| 담당자가 기존 삭제·제외를 확인하고 파일 부재 근거가 충분함 | 추가 삭제 없이 부재 재검증 |
| 경로 불일치, 동명 파일 중복, 행 식별 불명확, 목표값 미확정 | 보류 및 확인 필요 |

파일 미발견만으로 과거 삭제 이력을 증명하거나 완료 처리하지 않습니다. 담당자의 기존 삭제·제외 확인과 실제 식별·검색 범위 검증이 함께 필요하며, 특정 폴더명이나 LLM의 삭제·제외 문구만으로 판정하지 않습니다.

### 4.9 데이터 유형별 처리 및 검증

- **CSV Validation:** CSV 파일과 행 식별자 구분, 데이터 그룹 및 상대경로 확인, 헤더와 논리 레코드 대조, 컬럼명 변경 및 제거 검증, 수치 유효범위 및 명시적 셀 수정 검증 *(현재 ⑤·⑥ CSV 자동 분기는 007 사업 기준)*
- **JSON Validation:** 파일 및 중첩 프로퍼티 경로 확인, 명확한 값 교체, 배열 요소 및 하위 구조 검증, 필수값·자료형 및 허용값 규칙 대조, 구문규칙에 근거한 필드 간 허용값 매핑 활용
- **Human-in-the-Loop & Audit Trail:** 검증된 수정 후보의 일괄 또는 개별 승인, 컬럼 전체에 영향을 주는 작업의 영향 범위 검토, 승인된 수정계획·수정승인이력·수정검증로그·전체 파일 검증목록·전체 데이터셋 검증요약 보관, SHA-256 기반 무결성 확인 및 실제 데이터 대조를 통한 ⑤→⑥ 결과 검증

정상·수정·보류 파일을 포함한 전체 보완 데이터셋을 별도 경로에 생성하며 원본을 덮어쓰지 않습니다. 전체 데이터셋 생성과 전체 검사 오류 해결은 서로 다른 개념입니다.

---

## 5. 성능 개선 및 품질 관리

### 5.1 Excel Generation Optimization

대용량 오류 목록 처리 과정에서 Excel 글꼴·정렬 등 공통 서식을 재사용하고, 중복 XML 분석과 불필요한 읽기·해시 계산을 줄였으며, ③의 단계별 처리 시간을 기록하여 병목을 확인할 수 있도록 개선했습니다.

| 측정 항목 | 개선 전 | 개선 후 |
| --- | ---: | ---: |
| 대용량 CSV 사업의 보완결과서 초안 생성 (사용자 로컬 측정 사례) | 약 7분 | 약 2분 25초 |
| 소요시간 감소율 | 기준 | 약 **65.5%** |

> 2026.12.08 개발 과정에서 확인한 개별 로컬 실행 사례입니다. 모든 사업 또는 동일한 환경의 반복 벤치마크 결과를 의미하지 않으며, 외부 공개 전 실측 지표의 공개 허용 범위를 확인해야 합니다.

### 5.2 Common Engine Refactoring

기존 사업별 전체 Python 코드에서 공통 실행 로직을 분리함으로써 생성형 AI가 작성해야 하는 코드의 범위를 축소했습니다.

| 데이터 유형 | 기존 전체 코드 | 특화 플러그인 예제 |
| --- | ---: | ---: |
| CSV 기반 기후 데이터 | 419줄 | 약 60줄 |
| JSON 기반 음성 라벨링데이터 | 819줄 | 약 40줄 |

```mermaid
xychart-beta
    title "AI-generated Code Size (Lines)"
    x-axis ["CSV", "JSON"]
    y-axis "Lines of Code" 0 --> 900
    bar [419, 819]
    bar [60, 40]
```

> 첫 번째 막대는 기존 전체 코드, 두 번째 막대는 특화 검증 플러그인 예제의 분량입니다. 특화 플러그인 예제는 기존 전체 기능과 완전히 동등한 구현이 아니며, 코드 분량 축소는 모듈 분리 효과를 보여주는 참고 지표이므로 실제 생성 시간 및 검증 성능은 추가 측정이 필요합니다.

#### Expected Benefits

- AI 코드 생성 시간 단축
- 반복적인 공통 실행 코드 제거
- 코드 재사용성 및 일관성 향상
- 공통 엔진 중심의 유지보수
- 신규 데이터 유형에 대한 확장성 확보
- 특화 검증 코드의 검토 범위 축소

### 5.3 Golden Dataset & Regression Testing

현재 기준 데이터셋은 **CSV 행 단위의 기후 데이터와 JSON 기반의 음성 라벨링데이터 2종**입니다. 정상 결과서 및 기준 입력은 내부에서 관리하고, 변경된 프로그램을 동일한 기준으로 비교 검증합니다.

| 검증 영역 | 확인 항목 |
| --- | --- |
| 기능 안정성 | 동일 입력 조건에서 상태 판정 및 집계 일관성 |
| 출력 품질 | 기존값·목표값 보존, 표준 문구 및 Excel 양식 유지 |
| 데이터 무결성 | 원본 보존, 상대경로·파일 수·행 순서 유지 |
| Plugin Contract | 플러그인 인터페이스 및 반환 데이터 검증 |
| Static Code Review | 허용되지 않은 import 및 위험 코드 검사 |
| Compatibility | 기존 독립 Python 코드 및 신규 플러그인 실행 호환 |
| Regression Testing | CSV·JSON 기존 동작 및 자동 저장·UI 이벤트 |
| Performance Regression | 동일 조건에서 실행시간 및 병목 단계 비교 |

### 5.4 Test Results

| 테스트 항목 | 개발 기록 |
| --- | --- |
| 기존 회귀 테스트 v17 (`회귀테스트_v17.txt`) | 38개 테스트 성공 기록 *(후속 정책·UI 개선 테스트는 `test_trial/`에 포함)* |
| Common Engine v1 | 가상 데이터 기반 테스트 5종 통과 |
| CSV·JSON 특화 검증 | 예제 플러그인 작성 및 모의 데이터 검증 |
| 원본 데이터 보호 | 모의 데이터 해시 보존 확인 |
| 기존 실행 방식 호환성 | 가상 환경 기반 확인 |
| 실제 전체 사업 데이터 | 추가 검증 필요 |
| Sandbox | 향후 구현 예정 |

> 일부 실행 환경의 경고와 별개로, 소규모·모의 테스트 통과가 실제 전체 데이터셋이나 모든 신규 사업의 성공을 보장하지는 않습니다. 최신 전체 테스트 결과는 배포 환경에서 재실행하여 관리합니다.

---

## 6. 기술 스택

| 영역 | 기술 |
| --- | --- |
| Language | Python |
| Local UI | Gradio |
| Software Architecture | Plugin-based Modular Architecture |
| Design Patterns | Template Method 설계 원리, Strategy, Adapter |
| Design Principles | SoC, OCP, DRY, Low Coupling |
| Execution Engine | Common Engine v1 |
| Plugin Interface | Standard Plugin Contract v1 |
| Data Processing | Pandas, Python CSV/JSON, 경로 매핑 |
| Knowledge Base | Rule Knowledge Base |
| Validation | Deterministic Rule Engine, Data-specific Validation Plugins |
| Generative AI | ChatGPT, Gemini 등 수동 연계 |
| Output Management | Dynamic Output Policy Engine v1.2 |
| Reporting | openpyxl, Excel XML/ZIP, Windows Excel COM(pywin32) |
| Human Approval | Human-in-the-Loop |
| Data Integrity | SHA-256, Audit Trail |
| Testing | unittest, Golden Dataset, Regression Testing |
| Platform | Windows, Local Execution |

---

## 7. 프로젝트 구조

```text
data-guard/
├── dataguard_gradio_ui_v3.py
├── dataguard_gradio_ui_v3_1.py
│
├── dataguard_stage4_core.py
├── chatgpt_script_bridge.py
├── chatgpt_material_collector.py
├── chatgpt_csv_materials.py
├── csv_row_mapping.py
│
├── dataguard_rule_check.py
├── dataguard_stage4_policy.py
├── dataguard_output_policy.py
├── dataguard_value_rules.py
├── dataguard_absence_policy.py
│
├── dataguard_csv_report_editor.py
├── dataguard_report_data_editor.py
├── dataguard_full_dataset.py
│
├── examples_stage4_plugins/
│   ├── project_007_plugin.py
│   └── project_013_plugin.py
│
├── DataGuard_RuleKB_v01/
├── 1. RuleEngine/
├── 5. ExcelReport/
│
├── tests/
│   └── test_stage4_common_engine.py
├── test_trial/
├── experiments/
└── README.md
```

### Core Modules

| 모듈 / 경로 | 주요 역할 |
| --- | --- |
| `dataguard_gradio_ui_v3.py` | 메인 6단계 UI |
| `dataguard_gradio_ui_v3_1.py` | 대체 UI 진입점 |
| `dataguard_stage4_core.py` | 공통 실행 엔진 및 특화 플러그인 연계 |
| `chatgpt_script_bridge.py` | 프롬프트 생성, 코드 검토, 실행 및 자동 보관 |
| `chatgpt_material_collector.py` | 대표 오류 자료 수집 |
| `chatgpt_csv_materials.py` | CSV 행 기반 대표 샘플 수집 |
| `csv_row_mapping.py` | 파일명·그룹·행 식별자 매핑 |
| `dataguard_rule_check.py` | 규칙 일치 여부 확인 및 문의 메시지 |
| `dataguard_stage4_policy.py` | ④ 출력 통제 및 실제 데이터 대조 |
| `dataguard_output_policy.py` | 동적 표준 출력 정책 |
| `dataguard_value_rules.py` | 허용값 및 필드 매핑 검증 |
| `dataguard_absence_policy.py` | 공통 파일 부재 판정 |
| `dataguard_csv_report_editor.py` | CSV 수정계획·수정·최종 반영 |
| `dataguard_report_data_editor.py` | JSON 수정계획·수정·최종 반영 |
| `dataguard_full_dataset.py` | 전체 데이터셋·승인·무결성 검증 |
| `examples_stage4_plugins/` | 데이터별 특화 검증 플러그인 예제 (`project_007_plugin.py`, `project_013_plugin.py`) |
| `DataGuard_RuleKB_v01/` | 규칙 추출 및 검증 코드 |
| `1. RuleEngine/` | 기존 규칙 엔진 및 검증 도구 |
| `5. ExcelReport/` | Excel 생성·서식·규칙 시트 복원 |
| `tests/`, `test_trial/` | 단위 및 회귀 테스트 (`test_stage4_common_engine.py` 등) |
| `experiments/` | 별도 연구·실험 코드 |

> 위 구조는 주요 소스 중심으로 정리한 것입니다. 내부 규칙 사전, 라벨링데이터, 보고서, 실행 결과물 및 백업 폴더는 공개 배포 구성에서 제외합니다.

---

## 8. 로컬 실행 방법

### Requirements

- **Windows**
- **Python**
- **Microsoft Excel** (원본 규칙 시트 복원 기능)
- **승인된 내부 데이터 및 표준양식**

### Installation & Execution

프로젝트 루트에서 PowerShell을 실행합니다.

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install gradio pandas openpyxl pywin32
.\.venv\Scripts\python.exe dataguard_gradio_ui_v3.py
```

- 기본 접속 주소는 `http://127.0.0.1:7860`이며 포트 사용 여부에 따라 달라질 수 있습니다.
- `share=False` 및 로컬호스트 바인딩으로 실행합니다. Windows 파일 탐색기 버튼은 로컬 PC에서 사용하는 기능입니다.
- ③ 초안 생성에는 `5. ExcelReport/보완결과서_표준양식.xlsx`가 필요합니다. 공개 저장소에 양식이 없다면 해당 기능을 그대로 실행할 수 없습니다.
- `artifact_tool`이 없는 환경에서는 기존 로컬 Excel 생성 경로를 사용합니다.
- 실제 패키지 호환성을 확인하고 운영 환경의 검증된 버전을 관리해야 합니다.

### Run Tests

```powershell
python -m unittest discover -s test_trial -p "test_*.py" -v
python -m unittest discover -s tests -p "test_*.py" -v
```

> 테스트 중 일부는 실행 환경, 로컬 모듈, 테스트용 양식 또는 별도 의존성이 필요할 수 있습니다. 실제 데이터 대신 승인된 비식별 테스트 자료를 사용하세요.

---

## 9. 산출물 및 자동 보관

```text
Windows 바탕화면/
├── 파이썬 코드/
│   └── 검토한 특화 검증 Plugin.py
│
├── 보완결과서 집합/
│   ├── 보완결과서 초안/
│   ├── (사업번호)구문정확성_보완결과서_…xlsx
│   └── 보완_1차_결과서/
│
└── 보완_1차/
    └── 실행_…/
        └── 보완_1차/
            ├── 1.원천데이터_1차/
            ├── 2.라벨링데이터_1차/
            └── 3.Other_1차/
                ├── 승인된_수정계획.csv
                ├── 수정승인이력.json
                ├── 수정검증로그_…csv
                ├── 전체파일_검증목록.csv
                └── 전체데이터셋_검증요약.json
```

저장 위치와 실행 폴더명은 설정 및 실행 시점에 따라 달라질 수 있습니다. 원본 데이터 및 이전 결과서를 보존하는 것을 원칙으로 하며, ③·④·⑤·⑥에서 해당 폴더를 Windows 파일 탐색기로 열 수 있습니다.

### 수정계획서 파일명 표준화

다수의 사업을 동시에 처리할 경우 수정계획서의 혼동을 방지하기 위해 사업번호, 데이터명, 보완회차 및 작성일을 포함하는 파일명 규칙을 설계했습니다.

```text
(사업번호)구문정확성_보완결과서_데이터명_1차_작성일_수정계획.csv
```

CSV 및 JSON 수정계획서에 동일한 명명 규칙을 적용하는 코드 수정안을 마련했으며, 실제 적용 및 실행 테스트가 필요합니다.

---

## 10. 보안 및 적용 범위

### Security & Guardrails

- 원본 데이터 및 검사결과서 보호
- 외부 생성 코드의 정적 위험 함수 검사
- 플러그인 표준 계약 검사
- 지원되지 않는 import 및 실행 방식 제한
- 데이터 수정 전 담당자 승인
- 불명확한 수정값의 임의 생성 및 적용 금지
- 실제 수정 후 재검증 및 무결성 확인
- 승인 이력 및 검증 근거 보관

> 외부 생성 Python 코드의 역할을 특화 검증으로 제한하지만, 정적 검사와 인터페이스 제한만으로 코드의 안전성을 완전히 보장할 수는 없습니다. 완전한 샌드박스는 별도 구축이 필요합니다.

### Data Governance

- 회사 및 고객사 자료는 승인 없이 외부 서비스나 GitHub에 업로드하지 않습니다.
- 별도의 LLM API를 사용하지 않더라도 ChatGPT 또는 Gemini 웹에 자료를 첨부하는 것은 외부 전송에 해당합니다.
- 사내 검사결과서, 구문규칙, 원본 및 수정 데이터, 승인·검증 로그, 사용자 경로, 담당자 정보, 사업별 생성 코드, 영상 및 화면 캡처는 별도의 공개 승인이 필요합니다.
- `.gitignore`는 이미 추적된 파일이나 Git 이력을 제거하지 않습니다.

### Current Limitations

- 현재 공통 엔진의 주요 지원 범위는 CSV 행 단위 데이터와 개별 JSON 데이터입니다.
- 모든 CSV·JSON 구문규칙 및 모든 신규 사업의 자동 보완을 보장하지 않습니다.
- TXT·XML 등 새로운 데이터 유형에는 추가 어댑터 구현이 필요할 수 있습니다.
- 음성·이미지 원본의 의미 정확성 검증은 현재 지원 범위에 포함하지 않습니다.
- 전체 사업 데이터 기반 회귀 테스트 및 성능 검증은 추가 진행이 필요합니다.
- 로컬 PoC이며 다중 사용자 운영, 역할별 접근권한 제어, 운영 수준의 보안 감사는 별도 구축이 필요합니다.

---

## 11. 개발 이력 및 향후 계획

### Development History

| 시기 | 주요 개선 |
| --- | --- |
| **2026.11** | Rule Engine 및 Rule Knowledge Base 구축, 검사결과서 기반 Excel 초안 생성, ChatGPT 수동 연계 |
| **2026.12.01–04** | 6단계 UI 구성, CSV 행 매핑 및 JSON 수정 엔진, 전체 보완 데이터셋 생성, HITL 승인 및 최종 보고서 연계 |
| **2026.12.08** | 규칙 일치 여부 확인 및 문의 메시지, 전체 작업 진척률, 파일 자동 보관·폴더 열기, Excel 생성 성능 개선, Dynamic Output Policy v1.2, 공통 보완·부재 판정, 회귀 테스트 확장 |
| **2026.12.09** | 사업별 Python 코드 비교 분석, Common Engine과 Validation Plugin 분리, Plugin Architecture 전환, SW 디자인 패턴 및 설계 원칙 적용, 표준 Plugin Interface 구축, 생성형 AI 연계 방식 개선, 가상 데이터 회귀 테스트 및 기존 실행 방식 호환성 확인 |

### Roadmap

- **Phase 1. Rule-based Automation**
  - Rule Knowledge Base 구축
  - Rule Engine 기반 검증
  - 검사결과서 기반 Excel 자동 생성
  - CSV·JSON 보완 엔진
  - Human-in-the-Loop 적용
  - Dynamic Output Policy Engine v1.2
  - 전체 데이터셋 생성 및 재검증
  - Audit Trail 및 무결성 관리
- **Phase 2. Modular Architecture**
  - 사업별 공통·특화 로직 분석
  - Common Engine v1 구축
  - Plugin-based Architecture 적용
  - SW Design Patterns 적용
  - Standard Plugin Interface v1 구축
  - 생성형 AI 특화 검증 코드 생성 방식
  - 가상 데이터 기반 공통 엔진 테스트
  - 실제 사업 데이터 기반 회귀 테스트 확대
  - 수정계획서 사업별 파일명 표준화 적용
  - AI 코드 생성 시간 및 검증 성능 벤치마크
  - 신규 데이터 유형별 Adapter 확장
  - Sandbox 기반 외부 생성 코드 격리 실행
- **Phase 3. Agentic AI & Intelligent Validation**
  - GraphRAG 기반 규칙·오류·보완 이력 검색
  - LangGraph 기반 검증 워크플로 오케스트레이션
  - Multi-Agent 기반 특화 검증 및 예외 처리
  - 기존 검증 모듈의 Agent Tool 활용
  - 다양성 검증 전문 모듈 연계
  - ASR·NLP·Computer Vision 기반 의미 검증 모델 연계

### Future Architecture

```mermaid
flowchart TD
    A["DataGuard Common Engine"] --> B["Validation Plugins"]
    A -.-> C["GraphRAG"]
    A -.-> D["Agent Orchestration"]
    B --> E["Syntax Validation"]
    D -.-> F["Diversity Validation"]
    D -.-> G["Semantic Validation"]
    C -.-> D
    F -.-> H["Specialized Models"]
    G -.-> H
    E --> I["Human-in-the-Loop"]
    H -.-> I
    I --> J["Verified Dataset & Reports"]
```

향후 GraphRAG 및 Multi-Agent를 도입할 경우, 기존 공통 엔진과 특화 검증 모듈을 재사용 가능한 Agent Tool로 활용하는 방향을 검토합니다. 이는 현재 구현 완료 기능이 아닌 장기적인 연구·확장 후보입니다.

---

## 12. Engineering Highlights

### From Rule-based Automation to Plugin-based Modular Architecture

DataGuard는 단순히 사업별 Python 코드를 생성하고 실행하는 프로그램에서, 공통 실행 엔진과 데이터별 특화 검증 모듈을 분리한 시스템으로 발전하고 있습니다.

- **Reusability:** 공통 실행 로직의 중복 제거
- **Maintainability:** 모듈별 책임 분리 및 공통 엔진 중심 유지보수
- **Extensibility:** 표준 Plugin Interface 기반 신규 검증 전략 확장
- **Reliability:** 규칙 기반 검증, 담당자 승인 및 실제 데이터 재검증
- **Efficiency:** 생성형 AI 코드 작성 범위 축소
- **Cost Efficiency:** 별도의 LLM API 호출 없이 구독형 생성형 AI 활용

---

**DataGuard**  
Rule-based Validation · Plugin-based Architecture · Human-in-the-Loop · Automated Reporting  
규칙에 근거한 데이터 보완, 확장 가능한 소프트웨어 설계, 담당자 승인, 실제 데이터 재검증 및 일관된 결과서 생성.