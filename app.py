"""
app.py - the Streamlit screen for the PowerPoint Builder Agent.

This file only handles what the user SEES (layout, colors, logo, chat).
All of the thinking happens in agent.py.

Run it with:  streamlit run app.py
"""

import os
import re
import json
import shutil
from pathlib import Path
import streamlit as st
import streamlit.components.v1 as components

# On Streamlit Cloud the API key lives in Streamlit secrets, not in a .env file.
# Copy it into the environment BEFORE importing agent.py, which creates the OpenAI client.
try:
    if "OPENAI_API_KEY" in st.secrets:
        os.environ["OPENAI_API_KEY"] = st.secrets["OPENAI_API_KEY"]
except Exception:
    pass  # no secrets.toml when running locally; agent.py reads .env instead

# Stop with a clear message instead of a crash if the key can't be found anywhere
from dotenv import load_dotenv
load_dotenv()
if not os.environ.get("OPENAI_API_KEY"):
    st.error(
        "**OPENAI_API_KEY is missing.**\n\n"
        "- **Running locally:** create a `.env` file next to `app.py` containing `OPENAI_API_KEY=sk-...`\n"
        "- **On Streamlit Cloud:** open the app's **Settings → Secrets** and add `OPENAI_API_KEY = \"sk-...\"`"
    )
    st.stop()

import agent
import tools
import build_faiss_index

USER_AVATAR = "🙋"
# Agent icon: the robot PNG file saved next to app.py.
# (A PNG shows up at the right size in the chat; the SVG showed up tiny.)
# If the file is missing, fall back to an emoji so the app still runs.
if os.path.exists("agent_icon.png"):
    AGENT_AVATAR = "agent_icon.png"
else:
    AGENT_AVATAR = "🤖"

st.set_page_config(page_title="Multi-File PowerPoint Builder Agent", page_icon="🤖",layout="wide")

# ----------------------------------------------------------------------
# Visual styling: same scheme as the BSAN 340 Analytics Copilot
# White background, black monospace lettering, gold trim, dark-green accents.
# (Base theme colors live in .streamlit/config.toml)
# ----------------------------------------------------------------------
st.markdown("""<style>
html,body,[class*="css"],.stApp,textarea,input,button{font-family:ui-monospace,"SF Mono",Menlo,Consolas,"Liberation Mono",monospace !important}
.stApp,.stApp p,.stApp label,.stApp li,.stApp h1,.stApp h2,.stApp h3,.stApp h4,textarea,input{color:#000 !important}
div[data-testid="stCaptionContainer"],div[data-testid="stCaptionContainer"] *,div[data-testid="stFileUploaderDropzoneInstructions"] *{color:#000 !important;opacity:1 !important}
.block-container{padding-top:2rem;max-width:1200px}
section[data-testid="stSidebar"]{background:#FFF;border-right:2px solid #C9A227}
h1,h2,h3{font-weight:600 !important;letter-spacing:0 !important}
.stApp h2,.stApp h3{border-bottom:1px solid #C9A227;padding-bottom:.3rem}
section[data-testid="stSidebar"] h2,section[data-testid="stSidebar"] h3{font-size:.95rem !important;text-transform:lowercase}
section[data-testid="stSidebar"] h2::before,section[data-testid="stSidebar"] h3::before{content:"> ";color:#C9A227}
.welcome{border:2px solid #C9A227;outline:1px solid #C9A227;outline-offset:3px;border-radius:8px;padding:1rem 1.4rem;margin:4px 4px 1.1rem;line-height:1.7}
.welcome .title{color:#000;font-weight:600;font-size:1.05rem}.welcome .star{color:#C9A227}
.welcome .dim{color:#000;font-size:.9rem;padding-left:1.6rem}
.tips{color:#000;font-size:.85rem;margin:0 0 1.2rem .2rem}.tips b{color:#000;font-weight:600}
.cmd{display:inline-block;border:1px solid #C9A227;border-radius:4px;padding:1px 8px;margin:2px 4px 2px 0;color:#000;background:#FFF}
textarea,input,div[data-baseweb="input"],div[data-testid="stFileUploaderDropzone"]{border:1px solid #C9A227 !important;border-radius:6px !important}
div[data-testid="stExpander"] details{border:1px solid #C9A227 !important;border-radius:6px}
div[data-testid="stChatMessage"]{border:1px solid #C9A227;border-radius:8px;background:#FFF}
.stButton>button,.stDownloadButton>button{border:1px solid #C9A227;color:#000;background:#FFF;border-radius:6px}
.stButton>button:hover,.stDownloadButton>button:hover{background:#C9A227;color:#000;border-color:#C9A227}
div[data-testid="stChatInput"]{border:1px solid #C9A227;border-radius:8px}
hr{border-color:#C9A227 !important}
.stMain h3{margin-bottom:1rem !important}
.st-key-new_project button{border:none !important;background:transparent !important;box-shadow:none !important;padding:0 .3rem !important;min-height:0 !important}
.st-key-new_project button p{font-size:1.6rem !important;font-weight:400 !important;line-height:1 !important;color:#000 !important}
.st-key-new_project button svg,.st-key-new_project button [data-testid="stIconMaterial"]{display:none !important}
.st-key-new_project button:hover p{color:#C9A227 !important}
</style>""", unsafe_allow_html=True)

st.markdown(
    '<div class="welcome"><div class="title"><span class="star">✻</span> Welcome to <b>PowerPoint Builder Agent</b>!</div>'
    '<div class="dim">Turn spreadsheets, reports, and meeting notes into a first-draft PowerPoint.</div>'
    '<div class="dim">cwd: BSAN 400 / multi-file deck builder</div></div>',
    unsafe_allow_html=True,
)
st.markdown(
    '<div class="tips"><b>※ Tip:</b> try '
    + "".join(f'<span class="cmd">/{c}</span>' for c in ["read-files", "find-themes", "propose-storyline", "make-charts", "build-slides"])
    + '</div>',
    unsafe_allow_html=True,
)

# Inverted-color cursor + gold/green custom scrollbars (see ui_effects.js)
components.html("<script>" + Path(__file__).with_name("ui_effects.js").read_text(encoding="utf-8") + "</script>", height=0)

# ----------------------------------------------------------------------
# Projects: each set of PowerPoints lives in its own folder
#   projects/<name>/sources        uploaded files
#   projects/<name>/output         finished decks (+ /charts)
#   projects/<name>/chat.json      the conversation
#   projects/<name>/settings.json  audience + objective
# ----------------------------------------------------------------------
PROJECTS_FOLDER = "projects"
os.makedirs(PROJECTS_FOLDER, exist_ok=True)


def list_projects():
    return sorted(p for p in os.listdir(PROJECTS_FOLDER) if os.path.isdir(os.path.join(PROJECTS_FOLDER, p)))


def project_path(name, *parts):
    return os.path.join(PROJECTS_FOLDER, name, *parts)


def load_json(path, default):
    try:
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return default


def save_json(path, data):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2)


def create_project():
    """Runs when the user clicks Create in the + popover."""
    name = re.sub(r'[<>:"/\\|?*]', "", st.session_state.new_project_name).strip()
    if not name:
        st.session_state.project_error = "Give the project a name."
        return
    if name in list_projects():
        st.session_state.project_error = f'"{name}" already exists.'
        return
    tools.set_project(project_path(name))  # creates its folders
    st.session_state.project = name
    st.session_state.new_project_name = ""
    st.session_state.project_error = ""


SAMPLE_FOLDER = "sample_data"          # fictional demo files that ship with the repo
SAMPLE_PROJECT = "Sample Project"


def seed_sample_project():
    """Copies the fictional demo files into a ready-to-use project, so a fresh install
    (for example a newly deployed app) isn't empty."""
    tools.set_project(project_path(SAMPLE_PROJECT))  # creates its folders
    for name in os.listdir(SAMPLE_FOLDER):
        shutil.copy(os.path.join(SAMPLE_FOLDER, name), os.path.join(tools.SOURCE_FOLDER, name))
    save_json(project_path(SAMPLE_PROJECT, "settings.json"), {
        "audience": "Trailhead Outfitters leadership team",
        "objective": "Present the Q3 2026 results against target and recommend priorities for Q4",
    })


if not list_projects():
    if os.path.isdir(SAMPLE_FOLDER):
        seed_sample_project()
    else:
        tools.set_project(project_path("Project 1"))

# ----------------------------------------------------------------------
# Sidebar: choose project, upload files, audience, objective
# ----------------------------------------------------------------------
with st.sidebar:
    title_col, plus_col = st.columns([5, 1], vertical_alignment="center")
    title_col.header("1 · Choose your project")
    with plus_col.popover("+", help="Start a new project", type="tertiary", key="new_project"):
        st.text_input("New project name", key="new_project_name", placeholder="e.g. Q3 sales review")
        st.button("Create", on_click=create_project)
        if st.session_state.get("project_error"):
            st.caption(st.session_state.project_error)

    projects = list_projects()
    if st.session_state.get("project") not in projects:
        st.session_state.project = projects[0]
    project = st.selectbox("Project", projects, key="project", label_visibility="collapsed")

    # Point the agent's tools at this project's folders
    tools.set_project(project_path(project))
    chat_file = project_path(project, "chat.json")
    settings_file = project_path(project, "settings.json")

    # Each project keeps its own conversation
    if "chats" not in st.session_state:
        st.session_state.chats = {}
    if project not in st.session_state.chats:
        st.session_state.chats[project] = load_json(chat_file, [])
    st.session_state.chat_history = st.session_state.chats[project]

    st.header("2 · Choose your sources")
    uploaded_files = st.file_uploader(
        "Upload Excel, Word, PDF, notes, or old decks",
        accept_multiple_files=True,
        type=["xlsx", "xls", "csv", "docx", "pdf", "pptx", "txt", "md"],
        key=f"uploader_{project}",  # a fresh uploader per project
    )
    # Save each uploaded file into this project's sources folder. The uploader hands back the
    # same files on every rerun, so only write a file that is new or changed - rewriting it
    # would make the RAG index think the documents changed and rebuild it every time.
    for uploaded in uploaded_files:
        save_path = os.path.join(tools.SOURCE_FOLDER, uploaded.name)
        if not os.path.exists(save_path) or os.path.getsize(save_path) != uploaded.size:
            with open(save_path, "wb") as f:
                f.write(uploaded.getbuffer())

    # RAG: (re)build this project's FAISS index whenever its documents changed
    if not build_faiss_index.index_is_current(project_path(project)):
        with st.spinner("Indexing your documents for search..."):
            try:
                build_faiss_index.build_index(project_path(project))
            except Exception as error:  # e.g. no API key or no internet: the app still works without RAG
                st.warning(f"Could not index the documents for search: {error}")

    st.subheader("Files the agent can see")
    source_names = sorted(os.listdir(tools.SOURCE_FOLDER))
    if len(source_names) == 0:
        st.caption("No files yet.")
    for name in source_names:
        ext = name.lower().split(".")[-1]
        if ext in ["xlsx", "xls", "csv"]:
            icon = "📊"
        elif ext in ["docx", "txt", "md"]:
            icon = "📄"
        elif ext == "pdf":
            icon = "📕"
        elif ext == "pptx":
            icon = "🎞️"
        else:
            icon = "📎"
        st.write(f"{icon} {name}")

    st.header("3 · Frame the goal")
    # Audience/objective are saved per project. Load them once into the widget keys.
    audience_key, objective_key, theme_key = f"audience_{project}", f"objective_{project}", f"theme_{project}"
    if audience_key not in st.session_state:
        saved = load_json(settings_file, {})
        st.session_state[audience_key] = saved.get("audience", "")
        st.session_state[objective_key] = saved.get("objective", "")
        saved_theme = saved.get("theme", tools.DEFAULT_THEME)
        st.session_state[theme_key] = saved_theme if saved_theme in tools.THEMES else tools.DEFAULT_THEME

    def save_settings():
        save_json(settings_file, {
            "audience": st.session_state[audience_key],
            "objective": st.session_state[objective_key],
            "theme": st.session_state[theme_key],
        })

    # text_area (not text_input) so long answers wrap onto new lines;
    # height="content" makes the box grow as more text is typed.
    audience = st.text_area("Audience", placeholder="e.g. Executive leadership team",
                            height="content", key=audience_key, on_change=save_settings)
    objective = st.text_area("Objective", placeholder="e.g. Quarterly business review",
                             height="content", key=objective_key, on_change=save_settings)
    # Deck style: colors for the slides and charts of this project's decks
    st.selectbox("Deck style", list(tools.THEMES), key=theme_key, on_change=save_settings,
                 help="Colors used for slides and charts. Rebuild a deck to apply a new style.")
    swatches = "".join(
        f'<span style="display:inline-block;width:18px;height:18px;border-radius:4px;margin-right:4px;background:#{c}"></span>'
        for c in tools.THEMES[st.session_state[theme_key]]["palette"]
    )
    st.markdown(swatches, unsafe_allow_html=True)
    tools.set_theme(st.session_state[theme_key])

    # on_click runs BEFORE the script reruns, so the history is already empty
    # when the page is drawn (no leftover messages, no extra rerun needed).
    def start_over():
        st.session_state.chats[project] = []
        save_json(chat_file, [])

    st.button("🧹 Start over", on_click=start_over)

# ----------------------------------------------------------------------
# Show the conversation so far
# ----------------------------------------------------------------------
if len(st.session_state.chat_history) == 0:
    with st.chat_message("assistant", avatar=AGENT_AVATAR):
        st.write(
            "Hi! I'm your Multi-File PowerPoint Builder Agent. Upload your files, tell me the audience "
            "and objective on the left, then say **\"Propose a storyline\"**. "
            "You approve the outline before I build any slides."
        )

for message in st.session_state.chat_history:
    # Skip the behind-the-scenes tool messages; show only user and agent text
    if message["role"] == "user":
        with st.chat_message("user", avatar=USER_AVATAR):
            st.write(message["content"])
    elif message["role"] == "assistant" and message.get("content"):
        with st.chat_message("assistant", avatar=AGENT_AVATAR):
            st.write(message["content"])

# ----------------------------------------------------------------------
# Chat box
# ----------------------------------------------------------------------
user_input = st.chat_input("Ask the Deck Builder...")

if user_input:
    with st.chat_message("user", avatar=USER_AVATAR):
        st.write(user_input)

    with st.chat_message("assistant", avatar=AGENT_AVATAR):
        with st.spinner("Reading sources and thinking..."):
            reply = agent.run_agent(
                user_input,
                st.session_state.chat_history,
                audience=audience,
                objective=objective,
            )
        st.write(reply)
    save_json(chat_file, st.session_state.chat_history)

# ----------------------------------------------------------------------
# Show finished decks (download) and charts
# ----------------------------------------------------------------------
deck_files = [f for f in os.listdir(tools.DECK_FOLDER) if f.endswith(".pptx")]
if len(deck_files) > 0:
    st.divider()
    st.subheader("Your draft decks")
    for deck_name in deck_files:
        deck_path = os.path.join(tools.DECK_FOLDER, deck_name)
        with open(deck_path, "rb") as f:
            st.download_button(f"⬇️ Download {deck_name}", f.read(), file_name=deck_name)

chart_files = [f for f in os.listdir(tools.CHART_FOLDER) if f.endswith(".png")]
if len(chart_files) > 0:
    with st.expander("📈 Charts the agent created"):
        columns = st.columns(3)
        for i, chart_name in enumerate(chart_files):
            columns[i % 3].image(os.path.join(tools.CHART_FOLDER, chart_name), caption=chart_name)