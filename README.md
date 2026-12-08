# GraphPilot AI

**Agentic business intelligence workspace: ask grounded questions about your documents, delegate research to AI agents, analyze business data and generate decision-ready reports.**

**Live app:** https://graphpilot-with-abrarhassan.streamlit.app/
**Code:** https://github.com/abrarhassanai573/graphpilot-ai

## What the app does

GraphPilot AI brings four jobs into one Streamlit workspace:

1. **Document Q&A with citations.** Upload files or connect public links, then ask questions. Answers come from your sources and show where they were found.
2. **General AI chat.** A separate chatbot that answers from the model's general knowledge and never reads your uploaded documents.
3. **Agentic research.** Give the app a goal. A planner breaks it into steps, runs tools, gathers evidence and writes a report.
4. **Business analytics.** Upload a CSV or Excel file to get data-quality checks, correlations, feature importance and a baseline ML model.

## Pages

| Page | What it does |
| --- | --- |
| Overview | Workspace summary: connected sources, extracted characters, AI conversations and agentic runs. |
| Knowledge Base | Upload PDF, DOCX, PPTX, TXT, MD, CSV, XLSX and XLS files, or paste website, public Google Drive and YouTube links. Content is extracted and indexed for retrieval. |
| Document RAG Assistant | Answers only from your uploaded files and connected links, with source citations. Supports a response language setting. |
| GraphPilot Chatbot | General-purpose assistant. It does not attach your Knowledge Base to its prompts. |
| Agentic Lab | Runs a task through Plan, Tool selection, Tool execution, Evidence collection, Synthesis and Report. Three research modes: Independent AI research, Knowledge Base only, and Hybrid (Knowledge Base plus web). |
| Analytics | Reads uploaded CSV and XLSX datasets automatically for data-quality checks, correlation and feature-importance analysis, and an exploratory ML baseline. |
| Reports | Creates a report from independent research, your Knowledge Base, or both. You can review, edit and export it as TXT, PDF or PowerPoint. |
| Settings | Shows provider status, tests the AI providers, and includes a Security Center and a button to clear all session data. |

## How it works

- **Retrieval:** TF-IDF lexical retrieval with cosine similarity. Each chunk keeps source metadata so answers can cite where they came from.
- **Agent workflow:** a LangGraph planner, executor and synthesizer. The three research modes (independent, Knowledge Base only, hybrid) decide whether the agent reads your files, the web, or both.
- **AI providers:** Gemini is the primary provider. If a call fails, the app automatically falls back to Groq with Llama models. Available models are detected from each API key, so no model names are hardcoded.
- **Ingestion:** files, public websites, public Google Drive files and YouTube transcripts.
- **Analytics:** Pandas, NumPy and scikit-learn.
- **Interface:** Streamlit.

## Run it locally

1. Clone the repository and install the requirements:

```bash
git clone https://github.com/abrarhassanai573/graphpilot-ai.git
cd graphpilot-ai
pip install -r requirements.txt
```

2. Create `.streamlit/secrets.toml` and add your keys:

```toml
GEMINI_API_KEY = "your-gemini-key"
GROQ_API_KEY = "your-groq-key"
```

3. Start the app:

```bash
streamlit run app.py
```

On Streamlit Community Cloud, add the same two keys under **App settings > Secrets**. Never commit API keys to GitHub. The app reads them from Streamlit Secrets and never displays them.

## Security notes

- API keys are read from Streamlit Secrets and are never printed or stored in source code.
- Public URL fetching blocks localhost, private and reserved IP addresses to reduce server-side request forgery (SSRF) risk.
- Uploaded documents are kept only in the active Streamlit session. There is no persistent document database.
- The independent Chatbot and independent Agentic Research modes never attach Knowledge Base content to their prompts.

## Limitations

- This is a free Streamlit prototype, not a certified enterprise environment. It has no SSO, per-user roles, tenant isolation, audit logging or persistent encrypted storage, so do not upload confidential company documents.
- Google Drive ingestion needs a public or shareable file link. Private Drive access is not included.
- YouTube ingestion needs the video to have captions or a transcript.
- Web research depends on public search availability.
- Uploaded data and history last for the session only.
- The included ML model is an exploratory baseline, not a validated production prediction.
- Streamlit Cloud limits on upload size (200 MB per file), memory, execution time and API context still apply.
