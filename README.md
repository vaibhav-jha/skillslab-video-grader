# SkillsLab Video Grader

Automated grading for IBM SkillsBuild University project video submissions.

Uploads (or downloads) a project pitch video, runs a cheap audio-only pre-screen on Gemini Flash Lite to filter out non-project content, then runs full multimodal grading on Gemini Flash against the IBM SkillsBuild rubric (Completeness, Creativity, Design, Effectiveness). Also extracts named entities (team, project, IBM tech used). Submissions can be organized into groups and exported as `.xlsx`.

## Stack

- **Backend** — FastAPI (`src/api.py`, port `8000`)
- **UI** — Streamlit (`src/app.py`, port `8501`, calls the API over HTTP)
- **Models** — Gemini 2.5 Flash (grading), Gemini 2.5 Flash Lite (pre-screen)
- **Storage** — SQLite at `data/skillslab_v4.db`
- **Video ingest** — `yt-dlp` with a fallback scraper; YouTube URLs can be passed directly to Gemini via `Part.from_uri`

## Project layout

```
src/
  api.py                       FastAPI app — grading, groups, exports
  app.py                       Streamlit UI
  engine/
    grader.py                  Full-rubric grading on Gemini 2.5 Flash
    prescreener.py             Audio-only pre-screen on Gemini 2.5 Flash Lite
    entity_extractor.py        Team / project / IBM tech extraction
    video_downloader.py        yt-dlp + fallback URL resolver
  db/database.py               SQLite schema + CRUD
  grading_rubric/              IBM SkillsBuild rubric (source-of-truth docx)
data/
  skillslab_v4.db              SQLite DB
  videos/                      Cached downloaded videos
  group_xlsx/                  Original group spreadsheets
```

## Setup

```bash
# 1. Python env
conda create -n skillslab python=3.13 -y
conda activate skillslab
pip install -r requirements.txt

# 2. Gemini API key
export GEMINI_API_KEY=<your-key>     # or put it in ~/.zshrc
```

## Run

Two processes — start each in its own terminal:

```bash
# Terminal 1 — FastAPI
conda activate skillslab
uvicorn src.api:app --reload --port 8000

# Terminal 2 — Streamlit
conda activate skillslab
streamlit run src/app.py
```

UI: <http://localhost:8501> · API docs: <http://localhost:8000/docs>

## API

| Method | Path | Purpose |
| ------ | ---- | ------- |
| `POST` | `/prescreen` | Cheap audio-only relevance check |
| `POST` | `/grade` | Full grading + entity extraction (sync) |
| `POST` | `/grade/stream` | Same, with SSE progress events |
| `POST` | `/grade/batch/stream` | Grade many videos in parallel as a group |
| `POST` | `/groups` | Create a group |
| `GET`  | `/groups` | List groups with aggregate stats |
| `GET`  | `/groups/{id}` | Group + its submissions |
| `GET`  | `/groups/{id}/export/enriched` | Original xlsx with grading columns appended |
| `GET`  | `/submissions` | List graded submissions |
| `GET`  | `/submissions/export` | Export submissions as xlsx |
| `GET`  | `/health` | Health + Gemini quota status |

## Rubric

The four dimensions are equally weighted (0.25 each) and scored on a continuous 0.00–5.00 scale. Source rubric lives at `src/grading_rubric/`.

## Notes / quirks

- yt-dlp needs `--remote-components ejs:github` for current YouTube extractors.
- Gemini accepts YouTube URLs directly via `Part.from_uri`; other URLs are downloaded locally first and uploaded via the Files API.
- Don't combine `response_mime_type="application/json"` with video input — it returns 500s. The grader parses JSON out of plain-text responses instead.
