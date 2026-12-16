# 📈 Equity Research News Tool

An AI-powered multilingual equity and market research assistant built with *Python, **Streamlit, **LangChain, and **Groq. It fetches relevant news articles, applies date and sorting filters, generates structured 5-part equity research insights in **English, **Hindi, or **Spanish, displays visual charts and clickable news links, saves session history automatically, and exports formatted **Word (.docx)* reports.

## ✨ Key Features

- *Structured 5-Section Equity Research Insights: Generates organized analysis covering *Executive Summary, Key News Developments, Potential Business or Market Implications, Relevant Risks and Uncertainties, and Sources and Article Links.
- *Multilingual Support (English, Hindi, Spanish)*: Switch output and voice language from the sidebar, with automatic English-query fallback and translation when regional articles are sparse.
- *Voice-to-Text Input*: Record spoken queries using st.audio_input and transcribe them with Groq's whisper-large-v3 model (tuned for English/Hindi/Hinglish company and market terms).
- *Date & Relevance Filtering: Filter news by *All Recent, Today, Last 7 Days, or a Specific Date (last 30 days), sort by Newest First or Most Relevant, and filter out off-topic articles.
- *Interactive Views (Insights, Charts, Articles, News Links)*: Switch effortlessly between structured insights, source/date charts, color-coded article cards, and direct/portal news links.
- *Automatic Session History & Word (.docx) Export*: Automatically saves searches in the sidebar history and exports styled .docx reports with metadata tables, headings, insights, and article links.

## 🛠️ Tech Stack

- *Frontend & UI*: Streamlit, Custom CSS
- *LLM & Orchestration*: LangChain (langchain-groq, langchain-core), Groq LLM (GROQ_MODEL)
- *Speech-to-Text*: Groq Whisper (whisper-large-v3)
- *News Data*: NewsAPI (/v2/everything)
- *Document Export & Analytics*: python-docx, pandas

## 📁 Project Structure

```text
news_research_tool/
├── app.py                # Streamlit UI, session history, charts, cards, links & .docx export
├── langchain_config.py   # Whisper transcription, NewsAPI retrieval & LangChain research pipeline
├── requirements.txt      # Python dependencies
├── .env                  # API keys & model configuration (not committed to Git)
├── .gitignore            # Git ignore rules
└── README.md             # Project documentation