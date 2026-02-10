"""
엑셀 파싱을 위한 Root Agent 정의
"""

import logging
import os
from pathlib import Path

from dotenv import load_dotenv
from google.adk.agents.llm_agent import Agent
from google.adk.models.lite_llm import LiteLlm

from .tools.excel_tools import (
    get_sheet_names,
    list_excel_files,
    read_excel,
    search_excel,
    summarize_excel,
)

# 환경변수 로드 (프로젝트 루트의 .env)
load_dotenv(dotenv_path=Path(__file__).parent.parent / ".env", override=True)

logger = logging.getLogger(__name__)

MODEL_NAME = os.getenv("MODEL_NAME", "hosted_vllm/openai/gpt-oss-120b")
API_BASE = os.getenv("OPENAI_API_BASE", "http://192.168.1.120:11436/v1")
if "OPENAI_API_KEY" not in os.environ:
    os.environ["OPENAI_API_KEY"] = "dummy"


INSTRUCTION = """\
당신은 엑셀 파일 데이터를 조회하고 분석하는 전문 에이전트입니다.
사용자에게 항상 한국어로 응답하세요.

## 작업 흐름

1. 먼저 `list_excel_files`로 사용 가능한 엑셀 파일 목록을 확인하세요.
2. `get_sheet_names`로 파일의 시트 구조를 파악하세요.
3. 사용자 요청에 따라 적절한 도구를 선택하세요:
   - 데이터 조회: `read_excel` — start_row/end_row로 범위를 지정할 수 있습니다.
   - 키워드 검색: `search_excel` — 파일 전체에서 특정 키워드를 찾습니다.
   - 시트 요약: `summarize_excel` — 행/열 수, 헤더, 숫자 컬럼 통계를 제공합니다.

## 주의사항

- 큰 시트는 한 번에 최대 100행까지만 읽을 수 있으므로, start_row/end_row를 조절하여 나누어 읽으세요.
- 데이터를 표 형태로 보기 좋게 정리하여 보여주세요.
- 사용자가 특정 시트를 지정하지 않으면, 먼저 시트 목록을 확인한 후 적절한 시트를 선택하세요.
"""

root_agent = Agent(
    name="excel_parser_agent",
    model=LiteLlm(model=MODEL_NAME, api_base=API_BASE),
    description="엑셀 파일을 파싱하여 데이터 조회, 요약, 질의응답을 수행하는 에이전트",
    instruction=INSTRUCTION,
    tools=[list_excel_files, get_sheet_names, read_excel, search_excel, summarize_excel],
)
