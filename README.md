# Multi-File PowerPoint Builder Agent

**Live app:** https://thunyp-powerpoint-pal-app-bubeoa.streamlit.app

An AI agent that turns a pile of source files (Excel sheets, Word documents, PDFs,
meeting notes, old decks) into a first-draft PowerPoint. You upload the files, say who
the audience is and what the deck is for, and the agent proposes a storyline. Once you
approve the outline, it builds a styled `.pptx` with charts, tables and speaker notes.
You can also ask it questions about your documents, and it answers with citations.

## How it works

| File | What it does |
|---|---|
| `app.py` | Streamlit interface: projects, file uploads, chat, downloads. No agent logic. |
| `agent.py` | System prompt, RAG retrieval, and the agent loop (`run_agent`). |
| `tools.py` | The agent's tools: `list_sources`, `read_source`, `summarize_excel`, `query_data`, `calculate`, `make_chart`, `build_pptx`, `review_deck`. |
| `build_faiss_index.py` | RAG step 1: loads the documents, chunks them, embeds them and saves a FAISS index. |
| `ui_effects.js` | Custom cursor and scrollbars for the app. |
| `sample_data/` | Fictional demo documents and spreadsheet used to seed the Sample Project. |

**Routes the agent can take for a question:**
- **RAG**: a question about what the documents say. `agent.retrieve_context` finds the
  4 closest chunks in the project's FAISS index and adds them, labeled with file and page,
  to the question sent to the model.
- **Tools**: numbers from spreadsheets (`summarize_excel`, `query_data`) and exact arithmetic such as percentages and differences (`calculate`), reading a
  whole file (`read_source`), and building and checking the deck (`make_chart`,
  `build_pptx`, `review_deck`).
- **Both**: for example, a document fact plus a spreadsheet figure on the same slide.

**RAG settings** (in `build_faiss_index.py` and `agent.py`):
- Chunks of 1000 characters, roughly one paragraph, with 150 characters of overlap.
- The top 4 chunks are retrieved per question.

The comments next to each setting explain why these values were chosen. Spreadsheets
are left out of the index on purpose: numbers come from exact tool calculations, not text
search.

**Memory:** Streamlit reruns the whole script on every click, so each project's
conversation is kept in `st.session_state` and saved to `projects/<name>/chat.json`.
Each turn, the model receives the system prompt, the full history (including earlier
tool calls and results), and the new question with its retrieved excerpts.

**Terminal output:** for each question, the terminal shows the retrieved chunks with
their scores, every tool call with its arguments, and every tool result. Set
`DECK_DEBUG=0` to turn it off.

## Try it with the sample data

`sample_data/` holds a **fictional** company, Trailhead Outfitters, and its Q3 2026 review:
a sales spreadsheet (`q3_sales_data.csv`), meeting notes, a customer survey (`.docx`), a market
report (`.pdf`) and last quarter's deck (`.pptx`). On a fresh install the app copies them into a
ready-made **Sample Project**, with the audience and objective already filled in.

Example questions, one for each route the agent can take:

| Route | Question |
|---|---|
| RAG | What was decided about the East region expansion, and why? |
| Tool | What was total Q3 revenue by region? |
| Both | Did we beat the Q3 revenue target set in the meeting notes? |
| Out of scope | Who won the 2022 World Cup? |

Then ask it to *propose a storyline*, approve the outline, and download the deck.
Note that scanned or image-only PDFs have no text to read or search: use PDFs with real text.

## Run it locally

```bash
python -m venv .venv
.venv\Scripts\activate            # macOS/Linux: source .venv/bin/activate
pip install -r requirements.txt
```

Create a `.env` file next to `app.py`:

```
OPENAI_API_KEY=sk-...
```

Then start the app:

```bash
streamlit run app.py
```

To build a project's index by hand and print every chunk:

```bash
python build_faiss_index.py "Project 1"
```

## Deploying on Streamlit Community Cloud

Add the key under **App settings → Secrets**:

```toml
OPENAI_API_KEY = "sk-..."
```

`app.py` copies it into the environment at startup. Never commit `.env` or
`.streamlit/secrets.toml`; both are in `.gitignore`.
