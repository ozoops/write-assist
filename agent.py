from typing import Optional

from langchain_classic.agents import AgentExecutor, create_react_agent
from langchain_community.tools import DuckDuckGoSearchRun
from langchain_google_genai import ChatGoogleGenerativeAI
from langchain_openai import ChatOpenAI
from langchain_core.prompts import PromptTemplate
from langchain_core.tools import tool
from langchain_community.document_loaders import WebBaseLoader
from langchain_core.language_models.chat_models import BaseChatModel
from langchain_core.messages import AIMessage, HumanMessage
from ddgs import DDGS

from gptmodel import generate_article

# 1. Tools
search_tool = DuckDuckGoSearchRun()


@tool
def article_generator(
    facts: str,
    tone: Optional[str] = None,
    length_words: Optional[int] = None,
    style: Optional[str] = None,
    llm: BaseChatModel = None,
) -> str:
    """
    Generates an article based on provided facts.
    - facts: A string containing comma-separated facts.
    - tone: Desired tone (e.g., professional, reassuring).
    - length_words: Desired length in words.
    - style: Desired style (e.g., news report, editorial).
    - llm: The language model to use for generation.
    """
    prompt_role = """You are an assistant for reporters.
Your mission is to write an article based on the given FACTS.
Your article must follow these instructions. Also, you must not repeat the same word too many times. TONE, LENGTH, STYLE"""

    tone_value = tone or "neutral"
    length_value = length_words or 800
    style_value = style or "news article"

    try:
        length_value_int = int(length_value)
    except (TypeError, ValueError):
        length_value_int = 800

    full_prompt = f"""{prompt_role}
        FACTS : {facts}
        TONE: {tone_value}
        LENGTH:{length_value_int} words
        STYLE:{style_value}"""

    if llm:
        response = llm.invoke(full_prompt)
        return response.content
    else:
        # Fallback for GPT-4o if llm is not provided (should not happen with proper agent setup)
        return generate_article(prompt=full_prompt, model_choice="GPT-4o")


def _init_llm(model_choice: str = "GPT-4o") -> BaseChatModel:
    if model_choice == "GPT-4o":
        return ChatOpenAI(model_name="gpt-4o", temperature=0)
    if model_choice == "Gemini":
        return ChatGoogleGenerativeAI(model="gemini-pro", temperature=0)
    raise ValueError(f"Unknown model: {model_choice}")


@tool
def news_researcher(
    seeds: str,
    llm: BaseChatModel = None,
    max_articles_per_seed: int = 2,
) -> str:
    """
    Research recent news for the provided seed keywords and summarize key facts with sources.
    - seeds: comma-separated keywords to research.
    - llm: The language model to use for summarizing findings.
    - max_articles_per_seed: number of search hits to expand per seed.
    """
    if not seeds.strip():
        raise ValueError("At least one seed keyword is required.")

    queries = [token.strip() for token in seeds.split(",") if token.strip()]
    if not queries:
        raise ValueError("No valid seed keywords found.")

    research_notes: list[str] = []
    user_agent = (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    )

    with DDGS() as ddgs:
        for query in queries:
            search_results = ddgs.text(query, max_results=max_articles_per_seed)
            for result in search_results:
                url = result.get("href")
                title = result.get("title") or "제목 없음"
                snippet = result.get("body") or ""
                if not url:
                    continue
                try:
                    loader = WebBaseLoader(
                        url,
                        requests_kwargs={"headers": {"User-Agent": user_agent}, "timeout": 10},
                    )
                    documents = loader.load()
                except Exception:
                    documents = []

                combined_text = "\n\n".join(doc.page_content for doc in documents)[:5000]
                if not combined_text:
                    combined_text = snippet

                if not combined_text:
                    continue

                prompt = HumanMessage(
                    content=(
                        "다음 뉴스 기사에서 확인할 수 있는 사실을 3~5개의 핵심 bullet로 정리해 주세요. "
                        "각 bullet에는 구체적인 수치나 인용이 있다면 포함하고, 추측은 적지 마세요.\n\n"
                        f"제목: {title}\n"
                        f"URL: {url}\n\n"
                        f"내용 발췌:\n{combined_text}\n"
                    )
                )
                summary_msg: AIMessage = llm.invoke([prompt])  # type: ignore[arg-type]
                summary = summary_msg.content.strip()
                research_notes.append(
                    f"### {title}\n"
                    f"- 출처: {url}\n"
                    f"{summary}"
                )

    if not research_notes:
        return "검색 결과에서 활용 가능한 기사를 찾지 못했습니다."

    return "\n\n".join(research_notes)


def create_agent(
    model_name: str = "GPT-4o",
    keywords: str = "",
    length_instruction: str = "",
    length_words_target: Optional[int] = None,
    output_language: str = "한국어",
    writing_guidelines: str = "",
) -> AgentExecutor:
    print(f"[DEBUG] create_agent called with model_name: {model_name}")
    llm = _init_llm(model_name)

    # Create tool instances with the initialized llm
    current_article_generator = article_generator.with_config({"run_name": "ArticleGenerator"}).partial(llm=llm)
    current_news_researcher = news_researcher.with_config({"run_name": "NewsResearcher"}).partial(llm=llm)

    current_tools = [search_tool, current_news_researcher, current_article_generator]

    prompt = PromptTemplate.from_template(PROMPT_TEMPLATE).partial(
        keywords=keywords if keywords else "없음",
        length_instruction=length_instruction or "약 1,000자 내외로 작성하세요.",
        length_words_target=str(length_words_target or 600),
        output_language=output_language,
        writing_guidelines=writing_guidelines or "특별한 지침이 없습니다.",
    )
    agent = create_react_agent(llm, current_tools, prompt)
    return AgentExecutor(agent=agent, tools=current_tools, verbose=True, handle_parsing_errors=True)
