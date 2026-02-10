# Hana - Excel Parser Agent

Google ADK 기반의 엑셀 파일 분석 에이전트. `documents/` 디렉토리에 엑셀 파일을 넣으면 모든 시트를 파싱하여 구조화된 마크다운으로 변환하고, LLM을 통해 데이터 조회/요약/질의응답을 수행한다.

## 지원 파일 형식

| 형식 | 라이브러리 | 비고 |
|------|-----------|------|
| `.xlsx` (Office Open XML) | openpyxl | 기본 |
| `.xls` (OLE2/BIFF) | xlrd | 구형 Excel 97-2003 |
| DRM/IRM 암호화 파일 | - | 자동 감지 후 안내 메시지 표시 |

확장자와 실제 포맷이 다른 경우(예: `.xlsx` 확장자이지만 실제로는 OLE2 형식) 자동으로 폴백하여 처리한다.

## 프로젝트 구조

```
hana/
├── .env                          # 환경변수 (모델, API 엔드포인트)
├── pyproject.toml
├── documents/                    # 엑셀 파일을 여기에 배치
│   └── *.xlsx / *.xls
└── excel_parser_agent/
    ├── __init__.py
    ├── agent.py                  # root_agent 정의
    └── tools/
        ├── __init__.py
        └── excel_tools.py        # 엑셀 파싱 도구
```

## 설치

### 사전 요구사항

- Python 3.13+
- [uv](https://docs.astral.sh/uv/) 패키지 매니저

### 설치 순서

```bash
# 1. 저장소 클론
git clone <repository-url>
cd hana

# 2. 의존성 설치
uv sync

# 3. 환경변수 설정
cp .env.example .env  # 또는 직접 .env 파일 생성
```

### 환경변수 설정 (`.env`)

```env
# OpenAI 호환 API 엔드포인트
OPENAI_API_BASE=http://192.168.1.120:11436/v1

# API Key (자체 호스팅 vLLM인 경우 dummy 사용)
OPENAI_API_KEY=dummy

# 모델명 (LiteLLM 형식)
MODEL_NAME=hosted_vllm/openai/gpt-oss-120b
```

다른 LLM 서비스를 사용하려면 [LiteLLM 문서](https://docs.litellm.ai/docs/providers)를 참고하여 `MODEL_NAME`을 변경한다.

**예시:**

```env
# OpenAI
MODEL_NAME=openai/gpt-4o
OPENAI_API_KEY=sk-...

# Anthropic
MODEL_NAME=anthropic/claude-sonnet-4-20250514
ANTHROPIC_API_KEY=sk-ant-...
```

## 사용법

### 1. 엑셀 파일 배치

분석할 엑셀 파일을 `documents/` 디렉토리에 넣는다.

```bash
cp ~/Downloads/데이터.xlsx documents/
```

> **주의:** DRM(IRM) 보호가 걸린 파일은 파싱할 수 없다. Excel에서 `파일 > 정보 > 문서 보호 > 액세스 제한 > 제한 없음`으로 해제한 후 일반 `.xlsx`로 다시 저장해야 한다.

### 2. 에이전트 실행

```bash
uv run adk web .
```

브라우저에서 `http://localhost:8000` 접속 후 **excel_parser_agent**를 선택한다.

### 3. 대화 예시

```
사용자: 엑셀 내용을 파악해줘
에이전트: (load_all_documents 도구 호출 → 전체 데이터 로드)
         파일 "매출현황.xlsx"에는 3개 시트가 있습니다...

사용자: 1월 매출 합계를 알려줘
에이전트: 1월 매출 합계는 12,500,000원입니다.

사용자: 부서별로 비교해줘
에이전트: (표 형태로 부서별 비교 데이터 출력)
```

## 동작 방식

1. 사용자가 질문하면 에이전트가 `load_all_documents` 도구를 **1회 호출**
2. `documents/` 내 모든 엑셀 파일의 모든 시트를 파싱
3. 구조화된 마크다운 테이블로 변환하여 LLM 컨텍스트에 로드
4. 이후 추가 도구 호출 없이 로드된 데이터를 기반으로 답변

## 라이선스

MIT
