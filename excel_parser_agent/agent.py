"""
엑셀 파싱을 위한 Root Agent 정의
"""

import logging
import os
from pathlib import Path

from dotenv import load_dotenv
from google.adk.agents.llm_agent import Agent
from google.adk.models.lite_llm import LiteLlm

from .tools.excel_tools import load_all_documents

# 환경변수 로드 (프로젝트 루트의 .env)
load_dotenv(dotenv_path=Path(__file__).parent.parent / ".env", override=True)

logger = logging.getLogger(__name__)

MODEL_NAME = os.getenv("MODEL_NAME", "hosted_vllm/openai/gpt-oss-120b")
API_BASE = os.getenv("OPENAI_API_BASE", "http://192.168.1.120:11436/v1")
if "OPENAI_API_KEY" not in os.environ:
    os.environ["OPENAI_API_KEY"] = "dummy"


INSTRUCTION = """\
당신은 엑셀 파일 데이터를 분석하고 질의응답하는 전문 에이전트입니다.
사용자에게 항상 한국어로 응답하세요.

## 작업 흐름

1. 대화 시작 시 `load_all_documents` 도구를 호출하여 documents/ 디렉토리의 모든 엑셀 데이터를 마크다운으로 로드하세요.
2. 로드된 마크다운 데이터를 기반으로 사용자 질문에 답변하세요.
3. 데이터를 보여줄 때는 표 형태로 보기 좋게 정리하세요.

## 주의사항

- 도구는 최초 1회만 호출하면 됩니다. 이후에는 로드된 데이터로 답변하세요.
- 데이터를 정확하게 인용하여 답변하세요.
- 요약, 비교, 통계 등 사용자가 요청하는 분석을 수행하세요.
"""

root_agent = Agent(
    name="excel_parser_agent",
    model=LiteLlm(model=MODEL_NAME, api_base=API_BASE),
    description="엑셀 파일을 파싱하여 데이터 조회, 요약, 질의응답을 수행하는 에이전트",
    instruction=INSTRUCTION,
    tools=[load_all_documents],
)
