import os
from datetime import date, timedelta
import requests
from dotenv import load_dotenv
from groq import Groq
from langchain_groq import ChatGroq
from langchain_core.prompts import PromptTemplate
from langchain_core.output_parsers import StrOutputParser

load_dotenv()

GROQ_API_KEY = os.getenv("GROQ_API_KEY")
NEWS_API_KEY = os.getenv("NEWS_API_KEY")
GROQ_MODEL = os.getenv("GROQ_MODEL")

groq_llm = ChatGroq(
    api_key=GROQ_API_KEY,
    model=GROQ_MODEL,
    temperature=0.2,
)

groq_audio_client = Groq(api_key=GROQ_API_KEY)

LANGUAGE_CONFIG = {
    "English": {
        "newsapi_lang": "en",
        "whisper_lang": "en",
        "output_lang_name": "English",
    },
    "Hindi": {
        "newsapi_lang": "hi",
        "whisper_lang": "hi",
        "output_lang_name": "Hindi (हिन्दी देवनागरी लिपि में)",
    },
    "Spanish": {
        "newsapi_lang": "es",
        "whisper_lang": "es",
        "output_lang_name": "Spanish (Español)",
    },
}


def transcribe_audio(audio_file, language_label: str) -> str:
    """Convert recorded audio bytes into text using Groq Whisper with Hindi/English mix support."""
    audio_bytes = audio_file.getvalue()

    if not audio_bytes or len(audio_bytes) < 2000:
        return ""

    file_name = getattr(audio_file, "name", "voice_query.wav")

    transcription = groq_audio_client.audio.transcriptions.create(
        file=(file_name, audio_bytes),
        model="whisper-large-v3",
        prompt="रिलायंस इंडस्ट्रीज, टाटा मोटर्स, इन्फोसिस, शेयर बाजार, Reliance, Tata, Tesla, stock news.",
        temperature=0.0,
    )
    text = transcription.text.strip()

    hallucinations = {"thank you.", "thank you", "thanks for watching.", "you"}
    if text.lower() in hallucinations:
        return ""

    return text


def translate_query_to_english(query: str) -> str:
    """Translate non-English search query to English keywords for reliable NewsAPI search."""
    q_prompt = PromptTemplate(
        template=(
            "Translate the following search query into concise English search keywords for a news API. "
            "If it is already in English, return it unchanged. Output ONLY the search keywords, nothing else.\n\n"
            "Query: {query}"
        ),
        input_variables=["query"],
    )
    chain = q_prompt | groq_llm | StrOutputParser()
    return chain.invoke({"query": query}).strip()


def compute_date_range(
    date_option: str,
    specific_date: date | None = None,
) -> tuple[str | None, str | None]:
    """Return (from_date_iso, to_date_iso) for NewsAPI based on selected date filter."""
    today = date.today()

    if date_option == "Today":
        day_str = today.isoformat()
        return day_str, day_str

    if date_option == "Last 7 Days":
        start_day = today - timedelta(days=6)
        return start_day.isoformat(), today.isoformat()

    if date_option == "Specific Date" and specific_date is not None:
        day_str = specific_date.isoformat()
        return day_str, day_str

    return None, None


def _is_article_relevant(article: dict, query: str) -> bool:
    """Keep articles whose title or description actually mentions the query keywords."""
    title = (article.get("title") or "").strip()
    description = (article.get("description") or "").strip()
    if not title or title == "[Removed]":
        return False

    haystack = f"{title} {description}".lower()
    keywords = [word.strip().lower() for word in query.split() if len(word.strip()) >= 2]
    if not keywords:
        return True

    return any(kw in haystack for kw in keywords)


def get_news_articles(
    query: str,
    language_label: str,
    date_option: str = "All Recent",
    specific_date: date | None = None,
    sort_by: str = "publishedAt",
) -> list:
    """Fetch news articles using NewsAPI with date, sorting, and relevance filtering."""
    cfg = LANGUAGE_CONFIG.get(language_label, LANGUAGE_CONFIG["English"])
    url = "https://newsapi.org/v2/everything"
    from_date, to_date = compute_date_range(date_option, specific_date)

    base_params = {
        "q": query,
        "language": cfg["newsapi_lang"],
        "sortBy": sort_by,
        "pageSize": 10,
        "apiKey": NEWS_API_KEY,
    }
    if from_date:
        base_params["from"] = from_date
    if to_date:
        base_params["to"] = to_date

    response = requests.get(url, params=base_params, timeout=15)
    response.raise_for_status()
    raw_articles = response.json().get("articles", [])
    articles = [a for a in raw_articles if _is_article_relevant(a, query)]

    if not articles and cfg["newsapi_lang"] != "en":
        eng_query = translate_query_to_english(query)
        fallback_params = dict(base_params)
        fallback_params["q"] = eng_query
        fallback_params["language"] = "en"

        fb_response = requests.get(url, params=fallback_params, timeout=15)
        fb_response.raise_for_status()
        fb_raw = fb_response.json().get("articles", [])
        articles = [a for a in fb_raw if _is_article_relevant(a, eng_query)]

    return articles[:6]


def normalize_articles(articles: list) -> list[dict]:
    """Convert raw NewsAPI article dicts into clean structured items."""
    cleaned = []
    for idx, article in enumerate(articles, start=1):
        cleaned.append(
            {
                "index": idx,
                "title": article.get("title") or "Unavailable",
                "description": article.get("description") or "Description unavailable",
                "source": (article.get("source") or {}).get("name") or "Unknown source",
                "published": article.get("publishedAt") or "",
                "url": article.get("url") or "",
            }
        )
    return cleaned


def format_articles_metadata(articles: list) -> str:
    """Prepare readable metadata from retrieved news articles."""
    normalized = normalize_articles(articles) if articles and "index" not in articles[0] else articles
    summaries = []
    for item in normalized:
        summaries.append(
            f"Article {item['index']}\n"
            f"Title: {item['title']}\n"
            f"Description: {item['description']}\n"
            f"Source: {item['source']}\n"
            f"Published: {item['published']}\n"
            f"URL: {item['url']}\n"
        )
    return "\n".join(summaries)


translate_articles_prompt = PromptTemplate(
    template=(
        "Translate the following news article titles and descriptions strictly into {output_language}. "
        "Keep Article numbers, Source names, Published dates, and URLs intact. "
        "Do not add extra notes.\n\n{summaries}"
    ),
    input_variables=["output_language", "summaries"],
)
translate_articles_chain = translate_articles_prompt | groq_llm | StrOutputParser()


template = """
You are an expert equity research analyst assistant.
Your task is to analyze the provided news articles and write a structured research summary.

CRITICAL LANGUAGE INSTRUCTION:
You MUST write your ENTIRE response (including ALL headings, bullet points, and explanations) strictly in {output_language}.
Do NOT write in English unless {output_language} is English.

Research Query: {query}
Date Filter Applied: {date_label}
News Articles:
{summaries}

Structure your response into these 5 sections (translate the section headings into {output_language}):
1. Executive summary
2. Key news developments
3. Potential business or market implications
4. Relevant risks and uncertainties
5. Sources and article links

Strict Rules:
- Every single sentence and heading must be in {output_language}.
- Base your answer ONLY on the provided news articles.
- Do not invent facts, numbers, or links.
- Clearly distinguish reported facts from market implications.
- Do NOT output raw HTML tags like <br>. Use clean Markdown headings, bullet points, and line breaks.
"""

prompt = PromptTemplate(
    template=template,
    input_variables=["query", "date_label", "output_language", "summaries"],
)

research_chain = prompt | groq_llm | StrOutputParser()


def generate_research_bundle(
    query: str,
    language_label: str,
    date_option: str = "All Recent",
    specific_date: date | None = None,
    sort_by: str = "publishedAt",
) -> tuple[str, str, list[dict]]:
    """Return (research_summary, formatted_articles_text, structured_articles_list)."""
    raw_articles = get_news_articles(
        query=query,
        language_label=language_label,
        date_option=date_option,
        specific_date=specific_date,
        sort_by=sort_by,
    )
    if not raw_articles:
        return "", "", []

    structured_articles = normalize_articles(raw_articles)
    formatted_summaries = format_articles_metadata(structured_articles)
    cfg = LANGUAGE_CONFIG.get(language_label, LANGUAGE_CONFIG["English"])
    output_language = cfg["output_lang_name"]

    date_label = (
        f"Specific Date ({specific_date.isoformat()})"
        if date_option == "Specific Date" and specific_date is not None
        else date_option
    )

    insights = research_chain.invoke(
        {
            "query": query,
            "date_label": date_label,
            "output_language": output_language,
            "summaries": formatted_summaries,
        }
    ).replace("<br>", "\n").replace("<br/>", "\n")

    display_articles = formatted_summaries
    if language_label != "English":
        display_articles = translate_articles_chain.invoke(
            {
                "output_language": output_language,
                "summaries": formatted_summaries,
            }
        )

    return insights, display_articles, structured_articles


def generate_research_insights(
    query: str,
    language_label: str,
    date_option: str = "All Recent",
    specific_date: date | None = None,
    sort_by: str = "publishedAt",
) -> tuple[str, str]:
    """Backward-compatible wrapper returning (research_summary, formatted_articles)."""
    insights, display_articles, _ = generate_research_bundle(
        query=query,
        language_label=language_label,
        date_option=date_option,
        specific_date=specific_date,
        sort_by=sort_by,
    )
    return insights, display_articles