from __future__ import annotations

from typing import Dict, List, Optional
from pathlib import Path
from datetime import datetime
import re
import base64

import streamlit as st
from docx import Document
from fpdf import FPDF
from streamlit.components.v1 import html

from agent import create_agent

BASE_DIR = Path(__file__).resolve().parent
ASSETS_DIR = BASE_DIR / "assets"
EXPORT_DIR = BASE_DIR / "saved_articles"
EXPORT_DIR.mkdir(parents=True, exist_ok=True)
FONT_PATH = BASE_DIR / "fonts" / "NanumGothic.ttf"
FONT_AVAILABLE = FONT_PATH.exists()
BACKGROUND_PATH = ASSETS_DIR / "background.jpg"

WRITING_GUIDELINES = """독자들에게 감동과 공감을 불러일으키는 최고의 글쓰기를 위해 아래 지침을 반드시 준수하세요.

[1단계: 글의 목적과 독자 설정]
- 글의 궁극적인 목표를 명확히 하고, 독자가 느낄 감정(감동, 위로, 공감, 깨달음, 희망, 놀라움 등)을 분명히 하세요.
- 첫 문장에서 핵심 메시지를 전달하고 감정적인 반응을 유도하세요.
- 대상 독자를 구체적으로 상정하고, 그들의 배경지식과 관심사를 고려한 어휘·난이도를 사용하세요.

[2단계: 핵심 내용 및 관점 개발]
- 전달하고자 하는 주제, 메시지, 경험을 명확히 하세요.
- 정서적·사회적·윤리적 관점을 조합하여 감동과 공감을 이끌어 내세요.
- 정서적 관점: 감정 표현과 갈등 상황을 활용해 몰입감을 조성하세요.
- 사회적 관점: 보편적 경험과 사회적 맥락을 연결해 공감대를 형성하고 실질적 통찰을 제시하세요.
- 윤리적 관점: 독자가 가치 판단을 숙고하도록 도덕적·철학적 질문을 던지세요.
- 자신의 경험과 성찰을 솔직히 담아 진정성을 확보하세요.

[3단계: 글의 구성 및 표현 전략]
- 20자 내외의 매력적인 제목을 작성하세요.
- 강력한 첫 문장으로 독자의 주의를 끌고 핵심 메시지를 제시하세요.
- 짧고 명확한 문장을 사용하고, 어려운 용어에는 설명을 덧붙이세요.
- 서론-본론-결론 구조를 분명히 하고, 두괄식 전개로 흐름을 유지하세요.
- 구체적인 사례와 예시를 통해 독자의 공감과 이해를 돕고, 필요하면 시각 자료 활용을 제안하세요.

[4단계: 독자 참여 유도 및 마무리]
- 본문 중간 또는 결말에서 질문을 던져 독자의 생각을 자극하세요.
- 행동 제안과 핵심 메시지를 결론에서 다시 강조하고, 독자가 실천할 수 있는 방향을 제시하세요.
- 긍정적인 피드백과 자기 성찰을 통해 지속적인 글쓰기 동기를 부여하세요.

[기사 작성 시 추가 지침]
- 당신은 주어진 분야의 전문 기자입니다.
- 분량은 A4 반 장, 약 300-400 단어(1,200-1,600자)입니다.
- 헤드라인(20자 내외)과 리드 문단(5W1H 포함, 2-3문장), 본문 3-4문단, 인용문 1-2개, 마무리 문단을 포함하세요.
- 객관적이고 정확한 정보를 전달하고, 문단별 핵심 메시지를 명확히 하세요.
- 독자 관심사를 중심으로 구성하고 전문 용어에는 간단한 설명을 덧붙이세요.
- 모든 지침을 철저히 준수하며, 독자에게 감동과 공감을 주는 한국어 기사로 완성하세요.
"""


# --------------------------------------------------------------------------------------
# Length helpers

LENGTH_RULES: Dict[str, Dict[str, int]] = {
    "daily": {"sweetMin": 900, "sweetMax": 1400, "softMin": 600, "softMax": 1800, "hardMax": 8000},
    "issue": {"sweetMin": 1800, "sweetMax": 2500, "softMin": 1500, "softMax": 3200, "hardMax": 12000},
}


def count_graphemes(text: str) -> int:
    """Count grapheme clusters with regex fallback."""
    try:
        import regex as re
    except Exception:
        return len(list(text))
    return len(re.findall(r"\X", text))


def estimate_read_time(chars: int, chars_per_min: int = 400) -> Dict[str, str | int]:
    if chars <= 0:
        return {"mins": 0, "label": "0분"}
    minutes = max(1, round(chars / chars_per_min))
    return {"mins": minutes, "label": f"{minutes}분"}


def judge_length(chars: int, mode: str) -> str:
    rules = LENGTH_RULES[mode]
    if chars < rules["softMin"] * 0.7:
        return "tooShort"
    if chars < rules["sweetMin"]:
        return "nearMin"
    if chars <= rules["sweetMax"]:
        return "sweetSpot"
    if chars <= rules["softMax"]:
        return "slightlyLong"
    if chars <= rules["hardMax"]:
        return "longButOk"
    return "tooLong"


def length_hint(status: str, mode: str) -> str:
    rules = LENGTH_RULES[mode]
    hints = {
        "tooShort": "핵심 사례나 한 문단을 더 보태보면 좋아요.",
        "nearMin": f"조금만 더 쓰면 {rules['sweetMin']}자 스윗 스팟에 도달합니다.",
        "sweetSpot": "딱 좋아요. 읽기 호흡이 안정적이에요.",
        "slightlyLong": "조금 깁니다. 불필요한 수식어를 정리해볼까요?",
        "longButOk": "길지만 가치가 있다면 괜찮아요. 소제목으로 호흡을 쪼개주세요.",
        "tooLong": "너무 깁니다. 핵심만 남기고 별도 글로 나누는 걸 권해요.",
    }
    try:
        return hints[status]
    except KeyError as exc:  # pragma: no cover
        raise ValueError(f"Unknown length status: {status}") from exc


def analyze_text(text: str, mode: str) -> Dict[str, object]:
    chars = count_graphemes(text)
    status = judge_length(chars, mode)
    return {
        "chars": chars,
        "status": status,
        "hint": length_hint(status, mode),
        "readTime": estimate_read_time(chars),
    }


def build_josa_pattern() -> str:
    units = [
        "은",
        "는",
        "이",
        "가",
        "을",
        "를",
        "의",
        "에",
        "서",
        "으",
        "로",
        "와",
        "과",
        "랑",
        "하고",
        "도",
        "만",
        "까지",
        "부터",
        "마저",
        "조차",
        "처럼",
        "께",
        "께서",
        "뿐",
        "엔",
        "라도",
    ]
    return "".join(units)


KOREAN_JOSA = build_josa_pattern()


def has_seed_word(text: str, seed: str) -> bool:
    import re

    escaped = re.escape(seed)
    pattern = re.compile(rf"(?:^|\b|\s){escaped}(?:[{KOREAN_JOSA}]{{0,3}})?\b", re.IGNORECASE)
    return bool(pattern.search(text))


def suggest_openers(seeds: List[str], mode: str) -> List[str]:
    first = seeds[0] if len(seeds) > 0 else "오늘"
    second = seeds[1] if len(seeds) > 1 else "사소한"
    third = seeds[2] if len(seeds) > 2 else "장면"
    daily = f"{first}, {second} {third} 하나에서 이야기를 시작해요."
    hook = f"왜 지금 이 이야기를 하냐면, {first} {second}에 {third}가 있기 때문이에요."
    if mode == "daily":
        close = f"{first} 아침에 떠오른 {second} 하나가 종일 {third}을 바꿔놨어요."
    else:
        close = f"{first}를 넘기다 멈췄어요. {second}와 {third} 사이의 간극 때문이죠."
    return [daily, hook, close]


def pick_next_nudge(text: str, seeds: List[str]) -> str | None:
    for seed in seeds:
        if not has_seed_word(text, seed):
            return seed
    return None


def _sanitize_filename(text: str) -> str:
    slug = re.sub(r"[^\w\-가-힣]+", "_", text).strip("_")
    return slug or "article"


def _extract_title(content: str) -> str:
    stripped = content.strip()
    if not stripped:
        return "기사"
    first_line = stripped.splitlines()[0]
    return first_line[:30]


def save_to_docx(content: str, mode: str) -> Path:
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    title = _extract_title(content)
    filename = f"{timestamp}_{mode}_{_sanitize_filename(title)}.docx"
    path = EXPORT_DIR / filename

    document = Document()
    document.add_heading(title, level=1)
    document.add_paragraph(f"저장 시각: {datetime.now():%Y-%m-%d %H:%M}")
    document.add_paragraph("")
    for paragraph in content.splitlines():
        document.add_paragraph(paragraph if paragraph else "")
    document.save(path)
    return path


def save_to_pdf(content: str, mode: str) -> tuple[Path, bool]:
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    title = _extract_title(content)
    filename = f"{timestamp}_{mode}_{_sanitize_filename(title)}.pdf"
    path = EXPORT_DIR / filename

    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()

    font_warning = False
    if FONT_AVAILABLE:
        pdf.add_font("Custom", "", FONT_PATH.as_posix(), uni=True)
        pdf.set_font("Custom", size=12)
    else:
        font_warning = True
        pdf.set_font("Helvetica", size=12)

    pdf.multi_cell(0, 10, f"{title}\n저장 시각: {datetime.now():%Y-%m-%d %H:%M}\n")
    for paragraph in content.splitlines():
        if paragraph.strip():
            pdf.multi_cell(0, 8, paragraph)
        else:
            pdf.ln(4)
    pdf.output(path.as_posix())
    return path, font_warning


def list_saved_articles() -> List[Path]:
    files = sorted(EXPORT_DIR.glob("*.*"), key=lambda p: p.stat().st_mtime, reverse=True)
    return files


def add_seeds_from_input() -> None:
    raw = st.session_state.get("seed_input", "")
    if not raw.strip():
        return
    fragments = {frag.strip() for frag in raw.replace(",", ",").split(",") if frag.strip()}
    if not fragments:
        st.session_state.seed_input = ""
        return

    existing = {seed["word"] for seed in st.session_state.seeds}
    for frag in fragments:
        if frag not in existing:
            st.session_state.seeds.append({"word": frag, "locked": False})
    st.session_state.seed_input = ""


def remove_seed(index: int) -> None:
    if 0 <= index < len(st.session_state.seeds):
        st.session_state.seeds.pop(index)
        st.rerun()


def toggle_lock(index: int) -> None:
    if 0 <= index < len(st.session_state.seeds):
        st.session_state.seeds[index]["locked"] = not st.session_state.seeds[index]["locked"]
        st.rerun()


def append_opener(opener: str) -> None:
    if st.session_state.content:
        st.session_state.content += "\n\n" + opener
    else:
        st.session_state.content = opener
    st.rerun()


def run_agent(model: str, mode: str, seeds: List[str]) -> None:
    rules = LENGTH_RULES.get(mode, LENGTH_RULES["daily"])
    length_instruction = f"{rules['sweetMin']:,}~{rules['sweetMax']:,}자 (최소 {rules['sweetMin']:,}자 이상 작성)"
    length_words_target = max(600, round(rules["sweetMin"] / 2))

    keywords = ", ".join(seeds)
    draft = st.session_state.content
    summary = (
        "현재 초안이 비어 있습니다. 시드 키워드를 활용해 새 기사를 작성해 주세요."
        if not draft.strip()
        else "아래 초안을 길이 가이드에 맞춰 다듬어 주세요."
    )
    prompt = (
        f"{summary}\n\n"
        f"글쓰기 모드: {'데일리' if mode == 'daily' else '이슈 리포트'}\n"
        f"목표 분량: {length_instruction}\n"
        f"시드 키워드: {keywords or '없음'}\n"
        f"초안:\n{draft.strip() or '(없음)'}\n\n"
        "기사 작성 전에 반드시 `news_researcher` 도구로 최신 뉴스를 조사하고, 확인한 사실을 토대로 기사 구조를 잡으세요."
        f"필요하다면 `article_generator` 도구를 사용하고, length_words 인자로 약 {length_words_target}를 전달하세요."
        "\n출력은 기사 본문만 제공해 주세요.\n\n"
        "[작성 지침]\n"
        f"{WRITING_GUIDELINES}"
    )

    try:
        agent_executor = create_agent(
            model_name=model,
            keywords=keywords,
            length_instruction=length_instruction,
            length_words_target=length_words_target,
            output_language="한국어",
            writing_guidelines=WRITING_GUIDELINES,
        )
        result = agent_executor.invoke({"input": prompt})
        new_text = result.get("output", "").strip()
        if new_text:
            st.session_state["content_update"] = new_text
            st.session_state["ai_notice"] = "AI가 초안을 업데이트했습니다."
            st.rerun()
        else:
            st.warning("AI 응답이 비어 있습니다.")
    except Exception as exc:
        if model == "Gemini" and "GOOGLE_API_KEY" in str(exc):
            st.error("Gemini API 키가 설정되지 않았습니다. GOOGLE_API_KEY 환경 변수를 확인해주세요.")
        else:
            st.error(f"AI 호출 중 오류가 발생했습니다: {exc}")


# --------------------------------------------------------------------------------------
# Streamlit UI


st.set_page_config(page_title="Write Assist (Streamlit)", layout="wide")
st.title("✍️ Write Assist")
st.caption("시드 키워드를 기반으로 기사 초안을 빠르게 작성하고 길이를 분석하세요.")


def load_background_bytes() -> Optional[bytes]:
    """로컬 assets/background.jpg 파일만 로드합니다."""
    if BACKGROUND_PATH.exists():
        try:
            return BACKGROUND_PATH.read_bytes()
        except OSError:
            return None
    return None


def apply_custom_css() -> bool:
    """assets/background.jpg를 base64 인코딩하여 style.css에 삽입하고 Streamlit에 주입합니다."""
    background_bytes = load_background_bytes()
    css_path = BASE_DIR / "style.css"

    if not css_path.exists():
        st.error("치명적 오류: 'style.css' 파일을 찾을 수 없습니다. 파일을 생성했는지 확인하세요.")
        return False

    css_template = css_path.read_text(encoding="utf-8")

    if background_bytes:
        encoded_bg = base64.b64encode(background_bytes).decode()
        final_css = css_template.replace("[BASE64_PLACEHOLDER]", encoded_bg)
        st.markdown(f"<style>{final_css}</style>", unsafe_allow_html=True)
        return True

    st.markdown(
        """
        <style>
        /* Light Mode Fallback Styles */
        html, body, [class^="css"], .stTextArea textarea, .stButton button, .stMarkdown p, .stSelectbox div[data-baseweb="select"] > div, .stSelectbox span, .stSelectbox svg {
            color: #0c1424;
        }
        .stMetric label, .stCaption, .stSuccess, .stWarning, .stInfo {
            color: #0c1424 !important;
        }
        .stApp .block-container {
            background: rgba(244, 247, 253, 0.95);
        }
        section[data-testid="stSidebar"] > div:first-child {
            background: rgba(240, 244, 252, 0.92);
        }
        .stTextArea textarea {
            background: rgba(248, 250, 253, 0.95);
        }
        </style>
        """,
        unsafe_allow_html=True,
    )
    st.write(
        f"배경 이미지를 불러오지 못했습니다. '{BACKGROUND_PATH.relative_to(BASE_DIR)}'를 추가해 주세요."
    )
    return False


def render_copy_button(text: str) -> None:
    """Render a floating copy-to-clipboard button for the draft text."""
    if not text.strip():
        return

    payload = base64.b64encode(text.encode("utf-8")).decode("ascii")
    html(
        f"""
        <div style="
            display:flex;
            justify-content:flex-end;
            margin-bottom:0.45rem;
            position:relative;
            z-index:20;">
            <button
                style="
                    display:inline-flex;
                    align-items:center;
                    gap:6px;
                    padding:6px 12px;
                    border-radius:12px;
                    border:1px solid rgba(255,255,255,0.32);
                    background:rgba(12,18,30,0.45);
                    color:#f4f6fb;
                    font-size:0.82rem;
                    cursor:pointer;
                    transition:all 0.2s ease;"
                onmouseover="this.style.background='rgba(12,18,30,0.65)';"
                onmouseout="this.style.background='rgba(12,18,30,0.45)';"
                data-content="{payload}"
                onclick="
                    const bytes = Uint8Array.from(atob(this.dataset.content), c => c.charCodeAt(0));
                    const decoded = new TextDecoder('utf-8').decode(bytes);
                    navigator.clipboard.writeText(decoded).then(() => {{
                        const toast = window.parent.document.createElement('div');
                        toast.textContent = '초안을 클립보드에 복사했어요';
                        toast.style.position = 'fixed';
                        toast.style.top = '20px';
                        toast.style.right = '24px';
                        toast.style.padding = '10px 16px';
                        toast.style.background = 'rgba(12,18,30,0.78)';
                        toast.style.color = '#f4f6fb';
                        toast.style.fontSize = '0.9rem';
                        toast.style.borderRadius = '12px';
                        toast.style.boxShadow = '0 10px 30px rgba(8,12,20,0.45)';
                        toast.style.zIndex = 99999;
                        window.parent.document.body.appendChild(toast);
                        setTimeout(() => toast.remove(), 1700);
                    }}).catch(() => {{
                        alert('복사에 실패했습니다. 다시 시도해 주세요.');
                    }});
                ">
                <span style="display:inline-flex; width:16px; height:16px;">
                    <svg viewBox="0 0 20 20" fill="none" xmlns="http://www.w3.org/2000/svg">
                        <rect x="6" y="6" width="11" height="11" rx="2.2" stroke="rgba(255,255,255,0.85)" stroke-width="1.6"/>
                        <path d="M4.5 13.5V4.8C4.5 3.81 5.31 3 6.3 3H13.5" stroke="rgba(255,255,255,0.65)" stroke-width="1.6" stroke-linecap="round"/>
                    </svg>
                </span>
                <span style="padding-top:1px;">복사</span>
            </button>
        </div>
        """,
        height=52,
    )


background_loaded = apply_custom_css()

if "seeds" not in st.session_state:
    st.session_state.seeds = []
if "seed_input" not in st.session_state:
    st.session_state.seed_input = ""
if "content" not in st.session_state:
    st.session_state.content = ""
if "ai_notice" not in st.session_state:
    st.session_state.ai_notice = ""
if st.session_state.get("content_update") is not None:
    st.session_state.content = st.session_state.pop("content_update")
if "export_message" not in st.session_state:
    st.session_state.export_message = ""
if "export_warning" not in st.session_state:
    st.session_state.export_warning = ""

sidebar = st.sidebar
sidebar.header("설정")
view_mode = sidebar.radio(
    "화면 모드",
    options=("글쓰기", "글쓰기 목록"),
    horizontal=False,
    key="view_mode_selector",
)

if view_mode == "글쓰기":
    model_choice = sidebar.selectbox("AI 모델", ("GPT-4o", "Gemini"), key="model_choice_selector")
    post_mode = sidebar.radio(
        "글쓰기 모드",
        options=("daily", "issue"),
        format_func=lambda value: "데일리" if value == "daily" else "이슈 리포트",
        key="post_mode_selector",
    )
    sidebar.text_input(
        "시드 단어 입력 (쉼표 구분)",
        key="seed_input",
        placeholder="예: 경제, 혁신, 스타트업",
        on_change=add_seeds_from_input,
    )
    if sidebar.button("추가", key="seed_add_button"):
        add_seeds_from_input()

    if st.session_state.seeds:
        sidebar.markdown("**현재 시드**")
        for seed in st.session_state.seeds:
            sidebar.markdown(f"- {seed['word']} ")
    else:
        sidebar.info("시드 단어를 추가하면 문장 제안과 키워드 체크를 도와드려요.")

    main_col, side_col = st.columns([3, 2])

    # 본문 작성 영역
    with main_col:
        st.subheader("시드 단어")
        seed_words = [seed["word"] for seed in st.session_state.seeds]
        if st.session_state.seeds:
            for idx, seed in enumerate(st.session_state.seeds):
                used = has_seed_word(st.session_state.content, seed["word"])
                cols = st.columns([4, 2, 2])
                status_label = "✅ 사용됨" if used else "⏳ 미사용"
                cols[0].markdown(f"- **{seed['word']}** ({status_label})")
                if cols[1].button("잠금 해제" if seed["locked"] else "잠금", key=f"lock_{idx}"):
                    toggle_lock(idx)
                if not seed["locked"]:
                    if cols[2].button("삭제", key=f"remove_{idx}"):
                        remove_seed(idx)
        else:
            st.write("아직 추가된 시드 단어가 없습니다.")

        if seed_words:
            st.subheader("시작 문장 제안")
            opener_cols = st.columns(3)
            for suggestion, col in zip(suggest_openers(seed_words, post_mode), opener_cols):
                if col.button(suggestion, key=f"opener_{suggestion}"):
                    append_opener(suggestion)

        next_nudge = pick_next_nudge(st.session_state.content, seed_words)
        if next_nudge:
            st.info(f"아직 **{next_nudge}**(을)를 사용하지 않았어요. 이번 문단에서 자연스럽게 넣어보세요.")

        st.subheader("글 초안")
        render_copy_button(st.session_state.content)
        st.text_area("직접 작성하거나 AI에게 부탁해보세요.", key="content", height=350)

        if st.session_state.get("ai_notice"):
            st.success(st.session_state["ai_notice"])
            st.session_state["ai_notice"] = ""

        ai_cols = st.columns(2)
        with ai_cols[0]:
            if st.button("AI에게 초안 작성/보강 요청", type="primary"):
                run_agent(model_choice, post_mode, seed_words)
        with ai_cols[1]:
            if st.button("초안 비우기", type="secondary"):
                st.session_state["content_update"] = ""
                st.session_state["ai_notice"] = ""
                st.rerun()

    # 분석 및 저장 영역
    with side_col:
        st.subheader("길이 분석")
        analysis = analyze_text(st.session_state.content, post_mode)
        st.metric("글자 수", f"{analysis['chars']:,}자")
        st.metric("예상 읽기 시간", analysis["readTime"]["label"])

        status_labels = {
            "tooShort": "조금 더 늘려보세요.",
            "nearMin": "거의 스윗 스팟입니다.",
            "sweetSpot": "이 길이가 딱 좋아요!",
            "slightlyLong": "약간 길어요.",
            "longButOk": "길지만 가치가 있다면 괜찮아요.",
            "tooLong": "다듬을 여지가 있어요.",
        }
        st.metric("현 상태", status_labels.get(analysis["status"], analysis["status"]))
        st.write(analysis["hint"])

        st.subheader("시드 사용 현황")
        seed_words = [seed["word"] for seed in st.session_state.seeds]
        used_count = sum(1 for seed in seed_words if has_seed_word(st.session_state.content, seed))
        st.write(f"{used_count} / {len(seed_words)}개의 시드 단어가 사용되었습니다.")

        if seed_words:
            unused = [seed for seed in seed_words if not has_seed_word(st.session_state.content, seed)]
            if unused:
                st.warning("미사용 시드: " + ", ".join(unused))
            else:
                st.success("모든 시드 단어가 본문에 포함되었습니다.")

        st.subheader("저장 및 파일 관리")
        if not st.session_state.content.strip():
            st.caption("작성된 내용이 있어야 저장할 수 있습니다.")
        if not FONT_AVAILABLE:
            st.caption("PDF 저장 시 한글이 깨질 수 있습니다. 'fonts/NanumGothic.ttf' 폰트를 추가하면 개선됩니다.")
        save_cols = st.columns(2)
        with save_cols[0]:
            if st.button("PDF로 저장", key="save_pdf", disabled=not st.session_state.content.strip()):
                path, font_warn = save_to_pdf(st.session_state.content, post_mode)
                st.session_state.export_message = f"PDF로 저장했습니다: {path.name}"
                st.session_state.export_warning = (
                    "PDF에 한글이 깨져 보인다면 'fonts/NanumGothic.ttf' 폰트를 추가한 뒤 다시 시도하세요."
                    if font_warn
                    else ""
                )
                st.rerun()
        with save_cols[1]:
            if st.button("Word로 저장", key="save_docx", disabled=not st.session_state.content.strip()):
                path = save_to_docx(st.session_state.content, post_mode)
                st.session_state.export_message = f"Word 파일로 저장했습니다: {path.name}"
                st.session_state.export_warning = ""
                st.rerun()

        if st.session_state.get("export_message"):
            st.success(st.session_state.export_message)
            st.session_state.export_message = ""
            if st.session_state.get("export_warning"):
                st.warning(st.session_state.export_warning)
                st.session_state.export_warning = ""


else:
    st.title("저장된 글 목록")
    files = list_saved_articles()
    if files:
        for file_path in files:
            stat = file_path.stat()
            modified = datetime.fromtimestamp(stat.st_mtime).strftime("%Y-%m-%d %H:%M")
            size_kb = stat.st_size / 1024
            info_col, download_col, delete_col = st.columns([3, 1, 1])
            info_col.markdown(f"**{file_path.name}** \n{modified} · {size_kb:.1f} KB")
            data = file_path.read_bytes()
            mime = (
                "application/pdf"
                if file_path.suffix.lower() == ".pdf"
                else "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            )
            download_col.download_button(
                "다운로드",
                data=data,
                file_name=file_path.name,
                mime=mime,
                key=f"page_download_{file_path.name}",
            )
            if delete_col.button("삭제", key=f"page_delete_{file_path.name}"):
                file_path.unlink(missing_ok=True)
                st.session_state.export_message = f"{file_path.name} 파일을 삭제했습니다."
                st.session_state.export_warning = ""
                st.rerun()
    else:
        st.info("저장된 파일이 없습니다.")
