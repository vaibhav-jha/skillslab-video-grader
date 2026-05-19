import os
import sys
import re
import json
import tempfile
import shutil

sys.path.insert(0, os.path.dirname(__file__))

from fastapi import FastAPI, UploadFile, File, Form, HTTPException
from fastapi.responses import StreamingResponse
from pydantic import BaseModel
from typing import Optional, List
from sse_starlette.sse import EventSourceResponse
import asyncio
import io
from openpyxl import Workbook
from openpyxl.styles import Font

from db.database import (
    init_db, save_submission, get_all_submissions, get_entities_for_submission,
    create_group, get_group_by_id, get_all_groups_with_stats,
    get_submissions_for_group, delete_group,
    set_group_source_xlsx_path, get_group_source_xlsx_path,
)
import base64
from openpyxl import load_workbook
from engine.grader import grade_video, upload_video_to_gemini, delete_video_from_gemini, check_quota
from engine.entity_extractor import extract_entities
from engine.video_downloader import download_video, normalize_url, resolve_url
from engine.prescreener import prescreen_video, transcribe_video

init_db()

app = FastAPI(
    title="SkillsLab Video Grader API",
    description="Grade IBM SkillsBuild project videos and extract entities.",
    version="1.1.0",
)


def _is_youtube_url(url: str) -> bool:
    return bool(re.match(r'https?://(www\.)?(youtube\.com|youtu\.be)/', url))


def _is_gemini_access_error(exc) -> bool:
    """True when Gemini's backend couldn't fetch the video (e.g. 403 on a YouTube URL)."""
    s = str(exc)
    return "403" in s or "PERMISSION_DENIED" in s or "Forbidden" in s or "FAILED_PRECONDITION" in s


def _add_costs(*costs):
    return {
        "input_tokens": sum(c["input_tokens"] for c in costs),
        "output_tokens": sum(c["output_tokens"] for c in costs),
        "thinking_tokens": sum(c["thinking_tokens"] for c in costs),
        "total_cost": round(sum(c["total_cost"] for c in costs), 6),
    }


def _save_upload_to_temp(file: UploadFile) -> str:
    tmp_dir = tempfile.mkdtemp()
    path = os.path.join(tmp_dir, file.filename or "upload.mp4")
    with open(path, "wb") as f:
        shutil.copyfileobj(file.file, f)
    return path


def _get_local_video(url: Optional[str], file: Optional[UploadFile]) -> tuple[Optional[str], str, str]:
    """Returns (video_path, source_type, source_value). video_path may be None for YouTube URLs
    when local download fails — the pipeline will then use the URL directly with Gemini."""
    if url:
        url = normalize_url(url)
        try:
            video_path = download_video(url)
        except Exception as e:
            if _is_youtube_url(url):
                return None, "url", url
            raise HTTPException(status_code=400, detail=f"Download failed: {e}")
        return video_path, "url", url
    elif file:
        video_path = _save_upload_to_temp(file)
        return video_path, "file", file.filename
    else:
        raise HTTPException(status_code=400, detail="Provide either 'url' or upload a 'file'.")


def _resolve_group_id(group_id: Optional[int], group_name: Optional[str], group_description: Optional[str]) -> Optional[int]:
    """If group_id is given, validate; else if group_name is given, create a new group."""
    if group_id is not None:
        if not get_group_by_id(group_id):
            raise HTTPException(status_code=404, detail=f"Group {group_id} not found.")
        return group_id
    if group_name:
        return create_group(group_name, group_description or "")
    return None


# ---------------------------------------------------------------------------
# Core pipeline — runs SYNC. Takes an `emit(event, data)` callback for progress.
# Returns a result dict (possibly with status="rejected" when pre-screen fails).
# ---------------------------------------------------------------------------
def _run_pipeline(
    video_path: str,
    source_type: str,
    source_value: str,
    skip_prescreen: bool,
    group_id: Optional[int],
    emit,
    metadata: Optional[dict] = None,
) -> dict:
    metadata = metadata or {}
    context = {
        "team_name": metadata.get("team_name") or "",
        "problem_statement": metadata.get("problem_statement") or "",
        "written_statement": metadata.get("written_statement") or "",
        "optional_poc_link": metadata.get("optional_poc_link") or "",
        "bucket": metadata.get("bucket") or "",
    }
    has_context = any(context.values())
    excel_row_index = metadata.get("excel_row_index")

    # If we couldn't download the video locally, pre-screen and transcription aren't possible.
    # Only YouTube URLs can still proceed — they're passed as a URL directly to Gemini.
    have_local = bool(video_path) and os.path.exists(video_path) if video_path else False
    if not have_local:
        if not (source_type == "url" and _is_youtube_url(source_value)):
            raise RuntimeError(
                f"No local video available and source is not a YouTube URL "
                f"({source_value}). Cannot proceed without a video file."
            )
        if not skip_prescreen:
            emit("progress", {"step": "prescreen", "message": "No local copy — skipping pre-screen and transcript."})
            skip_prescreen = True
    costs = []
    transcript = ""
    prescreen_result = None

    if not skip_prescreen:
        emit("progress", {"step": "prescreen", "message": "Running pre-screen (audio analysis)..."})
        prescreen_result, prescreen_cost = prescreen_video(video_path)
        costs.append(prescreen_cost)
        transcript = prescreen_result.get("transcript", "")

        ps_data = {
            "qualifies": prescreen_result.get("qualifies", False),
            "topics_found": prescreen_result.get("topics_found", []),
            "topics_missing": prescreen_result.get("topics_missing", []),
            "reason": prescreen_result.get("reason", ""),
            "transcript_summary": prescreen_result.get("transcript_summary", ""),
            "transcript": transcript,
            "cost": prescreen_cost,
        }
        emit("prescreen", ps_data)

        if not prescreen_result.get("qualifies", False):
            return {
                "status": "rejected",
                "source_type": source_type,
                "source_value": source_value,
                "prescreen": ps_data,
                "cost": prescreen_cost,
                "group_id": group_id,
                "team_name": context["team_name"],
                "bucket": context["bucket"],
                "hint": "Set skip_prescreen=true to force a full review.",
            }
        emit("progress", {"step": "prescreen", "message": f"Pre-screen passed. Topics: {len(prescreen_result.get('topics_found', []))}/6"})
    elif have_local:
        emit("progress", {"step": "transcribe", "message": "Transcribing audio..."})
        transcript, transcribe_cost = transcribe_video(video_path)
        costs.append(transcribe_cost)
        emit("progress", {"step": "transcribe", "message": "Transcription complete."})

    emit("progress", {"step": "upload", "message": "Preparing video for Gemini..."})
    used_direct_url = False
    if source_type == "url" and _is_youtube_url(source_value):
        video_source = source_value
        needs_cleanup = False
        used_direct_url = True
    else:
        video_source = upload_video_to_gemini(video_path)
        needs_cleanup = True
    emit("progress", {"step": "upload", "message": "Video ready."})

    emit("progress", {"step": "grading", "message": "Grading video against rubric..."})
    try:
        scores, feedback, grading_cost = grade_video(video_source, context=context if has_context else None)
    except Exception as e:
        if used_direct_url and _is_gemini_access_error(e) and video_path and os.path.exists(video_path):
            emit("progress", {"step": "upload", "message": "Gemini couldn't access the YouTube URL directly — uploading local copy as fallback..."})
            video_source = upload_video_to_gemini(video_path)
            needs_cleanup = True
            used_direct_url = False
            emit("progress", {"step": "grading", "message": "Retrying grading with uploaded video..."})
            scores, feedback, grading_cost = grade_video(video_source, context=context if has_context else None)
        else:
            raise
    costs.append(grading_cost)
    emit("progress", {"step": "grading", "message": f"Grading complete. Total: {scores['total']}/20"})

    emit("progress", {"step": "entities", "message": "Extracting entities..."})
    entities, entity_cost = extract_entities(video_source, context=context if has_context else None)
    costs.append(entity_cost)
    emit("progress", {"step": "entities", "message": f"Extracted {len(entities)} entities."})

    if needs_cleanup:
        try:
            delete_video_from_gemini(video_source)
        except Exception:
            pass

    total_cost = _add_costs(*costs)

    emit("progress", {"step": "saving", "message": "Saving to database..."})
    submission_id = save_submission(
        source_type, source_value, scores, feedback, entities,
        cost=total_cost, transcript=transcript, group_id=group_id,
        team_name=context["team_name"],
        problem_statement=context["problem_statement"],
        written_statement=context["written_statement"],
        optional_poc_link=context["optional_poc_link"],
        bucket=context["bucket"],
        excel_row_index=excel_row_index,
    )

    result = {
        "status": "graded",
        "submission_id": submission_id,
        "source_type": source_type,
        "source_value": source_value,
        "group_id": group_id,
        "team_name": context["team_name"],
        "bucket": context["bucket"],
        "scores": scores,
        "feedback": feedback,
        "entities": entities,
        "transcript": transcript,
        "cost": total_cost,
    }
    if prescreen_result:
        result["prescreen"] = {
            "qualifies": prescreen_result.get("qualifies", False),
            "topics_found": prescreen_result.get("topics_found", []),
            "transcript_summary": prescreen_result.get("transcript_summary", ""),
        }
    return result


# ---------------------------------------------------------------------------
# Async helper: run _run_pipeline in a thread, stream events via an asyncio.Queue.
# ---------------------------------------------------------------------------
async def _stream_pipeline_events(
    video_path: str,
    source_type: str,
    source_value: str,
    skip_prescreen: bool,
    group_id: Optional[int],
    metadata: Optional[dict] = None,
    event_wrapper=None,  # optional: transform each (event, data) pair before yielding
):
    """Yields SSE dicts for the lifetime of one pipeline run. Emits `result` (or `error`) at end."""
    loop = asyncio.get_event_loop()
    queue: asyncio.Queue = asyncio.Queue()
    SENTINEL = object()

    def emit(event, data):
        loop.call_soon_threadsafe(queue.put_nowait, (event, data))

    async def runner():
        try:
            result = await loop.run_in_executor(
                None, _run_pipeline,
                video_path, source_type, source_value, skip_prescreen, group_id, emit, metadata,
            )
            emit("result", result)
        except Exception as e:
            emit("error", {"detail": str(e)})
        finally:
            loop.call_soon_threadsafe(queue.put_nowait, SENTINEL)

    asyncio.create_task(runner())

    while True:
        item = await queue.get()
        if item is SENTINEL:
            return
        event, data = item
        if event_wrapper:
            event, data = event_wrapper(event, data)
        yield {"event": event, "data": json.dumps(data)}


# ---------------------------------------------------------------------------
# POST /prescreen
# ---------------------------------------------------------------------------
@app.post("/prescreen", summary="Pre-screen a video (cheap, audio-only)")
async def prescreen_endpoint(
    url: Optional[str] = Form(default=None),
    file: Optional[UploadFile] = File(default=None),
):
    video_path, source_type, source_value = _get_local_video(url, file)
    try:
        prescreen_result, cost = prescreen_video(video_path)
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))
    return {
        "source_type": source_type,
        "source_value": source_value,
        "qualifies": prescreen_result.get("qualifies", False),
        "topics_found": prescreen_result.get("topics_found", []),
        "topics_missing": prescreen_result.get("topics_missing", []),
        "reason": prescreen_result.get("reason", ""),
        "transcript_summary": prescreen_result.get("transcript_summary", ""),
        "cost": cost,
    }


# ---------------------------------------------------------------------------
# POST /grade  (blocking)
# ---------------------------------------------------------------------------
@app.post("/grade", summary="Full video grading + entity extraction")
async def grade_endpoint(
    url: Optional[str] = Form(default=None),
    file: Optional[UploadFile] = File(default=None),
    skip_prescreen: bool = Form(default=False),
    group_id: Optional[int] = Form(default=None),
    group_name: Optional[str] = Form(default=None),
    group_description: Optional[str] = Form(default=None),
    team_name: Optional[str] = Form(default=None),
    problem_statement: Optional[str] = Form(default=None),
    written_statement: Optional[str] = Form(default=None),
    optional_poc_link: Optional[str] = Form(default=None),
    bucket: Optional[str] = Form(default=None),
):
    video_path, source_type, source_value = _get_local_video(url, file)
    resolved_group_id = _resolve_group_id(group_id, group_name, group_description)
    metadata = {
        "team_name": team_name, "problem_statement": problem_statement,
        "written_statement": written_statement, "optional_poc_link": optional_poc_link,
        "bucket": bucket,
    }

    try:
        result = await asyncio.get_event_loop().run_in_executor(
            None, _run_pipeline,
            video_path, source_type, source_value, skip_prescreen, resolved_group_id,
            lambda ev, data: None, metadata,
        )
        return result
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Grading failed: {e}")


# ---------------------------------------------------------------------------
# POST /grade/stream  (single-video SSE)
# ---------------------------------------------------------------------------
@app.post("/grade/stream", summary="Full video grading with SSE progress streaming")
async def grade_stream_endpoint(
    url: Optional[str] = Form(default=None),
    file: Optional[UploadFile] = File(default=None),
    skip_prescreen: bool = Form(default=False),
    group_id: Optional[int] = Form(default=None),
    group_name: Optional[str] = Form(default=None),
    group_description: Optional[str] = Form(default=None),
    team_name: Optional[str] = Form(default=None),
    problem_statement: Optional[str] = Form(default=None),
    written_statement: Optional[str] = Form(default=None),
    optional_poc_link: Optional[str] = Form(default=None),
    bucket: Optional[str] = Form(default=None),
):
    video_path, source_type, source_value = _get_local_video(url, file)
    resolved_group_id = _resolve_group_id(group_id, group_name, group_description)
    metadata = {
        "team_name": team_name, "problem_statement": problem_statement,
        "written_statement": written_statement, "optional_poc_link": optional_poc_link,
        "bucket": bucket,
    }

    async def event_generator():
        async for ev in _stream_pipeline_events(
            video_path, source_type, source_value, skip_prescreen, resolved_group_id,
            metadata=metadata,
        ):
            yield ev

    return EventSourceResponse(event_generator())


# ---------------------------------------------------------------------------
# POST /grade/batch/stream  (multi-URL parallel SSE)
# ---------------------------------------------------------------------------
class BatchItem(BaseModel):
    url: str
    team_name: Optional[str] = None
    problem_statement: Optional[str] = None
    written_statement: Optional[str] = None
    optional_poc_link: Optional[str] = None
    bucket: Optional[str] = None
    excel_row_index: Optional[int] = None  # 1-based row in the source sheet


class BatchGradeRequest(BaseModel):
    items: List[BatchItem]
    group_id: Optional[int] = None
    group_name: Optional[str] = None
    group_description: Optional[str] = None
    skip_prescreen: bool = False
    source_xlsx_base64: Optional[str] = None  # original workbook to enrich on export


GROUP_XLSX_DIR = os.path.join(os.path.dirname(__file__), "..", "data", "group_xlsx")


def _persist_group_source_xlsx(group_id: int, xlsx_base64: str) -> Optional[str]:
    """Decode base64 xlsx bytes, save under data/group_xlsx/<group_id>.xlsx, record in DB."""
    try:
        xlsx_bytes = base64.b64decode(xlsx_base64)
    except Exception:
        return None
    os.makedirs(GROUP_XLSX_DIR, exist_ok=True)
    path = os.path.join(GROUP_XLSX_DIR, f"{group_id}.xlsx")
    with open(path, "wb") as f:
        f.write(xlsx_bytes)
    set_group_source_xlsx_path(group_id, path)
    return path


@app.post("/grade/batch/stream", summary="Grade multiple videos in parallel as one group")
async def grade_batch_stream_endpoint(req: BatchGradeRequest):
    """
    Accepts a list of items `{url, team_name?, problem_statement?, written_statement?, ...}`.
    All videos are treated as one group, processed in parallel.
    Event types:
    - `batch_start`: {group_id, group, count, items}
    - `item_progress`, `item_prescreen`, `item_result`, `item_error` — include {idx, url, team_name, ...}
    - `batch_complete`: {group_id, group, submissions, errors, total_cost}
    """
    items = [it for it in req.items if it.url and it.url.strip()]
    if not items:
        raise HTTPException(status_code=400, detail="Provide at least one item with a URL.")

    resolved_group_id = _resolve_group_id(req.group_id, req.group_name, req.group_description)
    if resolved_group_id is None:
        raise HTTPException(status_code=400, detail="Provide group_id or group_name for a batch.")

    # Persist the original workbook (optional) so we can enrich it on export later.
    if req.source_xlsx_base64:
        try:
            _persist_group_source_xlsx(resolved_group_id, req.source_xlsx_base64)
        except Exception:
            pass  # non-fatal — grading still proceeds without the enriched export

    group = get_group_by_id(resolved_group_id)

    # Cap parallelism to avoid thrashing yt-dlp / Gemini / thread pool when batches are large.
    # Each "slot" runs a full pipeline (download + prescreen + grade + entities) back-to-back.
    MAX_CONCURRENT = 20
    semaphore = asyncio.Semaphore(MAX_CONCURRENT)

    async def event_generator():
        loop = asyncio.get_event_loop()
        queue: asyncio.Queue = asyncio.Queue()
        DONE = object()
        completion = {"results": [None] * len(items), "errors": [None] * len(items)}

        def make_wrapper(idx, item: BatchItem):
            original = item.url
            def wrap(event, data):
                payload = {"idx": idx, "url": original, "team_name": item.team_name or ""}
                if isinstance(data, dict):
                    payload.update(data)
                else:
                    payload["value"] = data
                return f"item_{event}", payload
            return wrap

        async def process_one(idx, item: BatchItem):
            original_url = item.url.strip()
            metadata = {
                "team_name": item.team_name,
                "problem_statement": item.problem_statement,
                "written_statement": item.written_statement,
                "optional_poc_link": item.optional_poc_link,
                "bucket": item.bucket,
                "excel_row_index": item.excel_row_index,
            }

            def _progress(step, message):
                queue.put_nowait(("item_progress", {
                    "idx": idx, "url": original_url, "team_name": item.team_name or "",
                    "step": step, "message": message,
                }))

            # Wait for a concurrency slot. Emit so the user sees the task is queued but alive.
            _progress("waiting", f"Waiting for free slot (max {MAX_CONCURRENT} concurrent)...")
            async with semaphore:
                _progress("resolve", "Checking video source...")

                # Resolve indirections (GitHub repo README, youtu.be normalization).
                try:
                    effective_url = await loop.run_in_executor(None, resolve_url, original_url)
                except Exception as e:
                    err = {"idx": idx, "url": original_url, "team_name": item.team_name or "", "detail": f"url resolution failed: {e}"}
                    queue.put_nowait(("item_error", err))
                    completion["errors"][idx] = err
                    return
                if effective_url != original_url:
                    _progress("resolve", f"Resolved to: {effective_url}")

                _progress("download", "Downloading video (yt-dlp/gdown)...")
                video_path = None
                try:
                    video_path = await loop.run_in_executor(None, download_video, effective_url)
                    _progress("download", "Downloaded. Preparing for Gemini...")
                except Exception as e:
                    # YouTube URLs can still be handled: Gemini may be able to fetch directly even
                    # when yt-dlp can't. Non-YouTube URLs require a local copy, so give up there.
                    if not _is_youtube_url(effective_url):
                        err = {"idx": idx, "url": original_url, "team_name": item.team_name or "", "detail": f"download failed: {e}"}
                        queue.put_nowait(("item_error", err))
                        completion["errors"][idx] = err
                        return
                    _progress("download", "yt-dlp couldn't fetch; trying Gemini direct (no pre-screen).")

                wrapper = make_wrapper(idx, item)

                def emit(event, data):
                    ev, payload = wrapper(event, data)
                    loop.call_soon_threadsafe(queue.put_nowait, (ev, payload))

                try:
                    result = await loop.run_in_executor(
                        None, _run_pipeline,
                        video_path, "url", effective_url, req.skip_prescreen, resolved_group_id, emit, metadata,
                    )
                    wrapped_result = {"idx": idx, "url": original_url, **result}
                    queue.put_nowait(("item_result", wrapped_result))
                    completion["results"][idx] = result
                except Exception as e:
                    err = {"idx": idx, "url": original_url, "team_name": item.team_name or "", "detail": str(e)}
                    queue.put_nowait(("item_error", err))
                    completion["errors"][idx] = err

        async def runner():
            await asyncio.gather(*[process_one(i, it) for i, it in enumerate(items)], return_exceptions=True)
            loop.call_soon_threadsafe(queue.put_nowait, DONE)

        asyncio.create_task(runner())

        yield {"event": "batch_start", "data": json.dumps({
            "group_id": resolved_group_id,
            "group": group,
            "count": len(items),
            "items": [{"idx": i, "url": it.url, "team_name": it.team_name or "", "bucket": it.bucket or ""}
                      for i, it in enumerate(items)],
        })}

        while True:
            item = await queue.get()
            if item is DONE:
                break
            ev, data = item
            yield {"event": ev, "data": json.dumps(data)}

        total_cost = _add_costs(*[
            r["cost"] for r in completion["results"] if r and r.get("cost")
        ]) if any(r for r in completion["results"]) else {
            "input_tokens": 0, "output_tokens": 0, "thinking_tokens": 0, "total_cost": 0.0,
        }

        yield {"event": "batch_complete", "data": json.dumps({
            "group_id": resolved_group_id,
            "group": group,
            "submissions": [r for r in completion["results"] if r],
            "errors": [e for e in completion["errors"] if e],
            "total_cost": total_cost,
        })}

    return EventSourceResponse(event_generator())


# ---------------------------------------------------------------------------
# Groups endpoints
# ---------------------------------------------------------------------------
class GroupCreate(BaseModel):
    name: str
    description: Optional[str] = ""


@app.post("/groups", summary="Create a new group")
async def create_group_endpoint(body: GroupCreate):
    if not body.name or not body.name.strip():
        raise HTTPException(status_code=400, detail="Group name is required.")
    group_id = create_group(body.name.strip(), body.description or "")
    return get_group_by_id(group_id)


@app.get("/groups", summary="List all groups with aggregate stats")
async def list_groups_endpoint():
    groups = get_all_groups_with_stats()
    for g in groups:
        src = get_group_source_xlsx_path(g["id"])
        g["has_source_xlsx"] = bool(src and os.path.exists(src))
    return {"groups": groups}


@app.get("/groups/{group_id}", summary="Get a group with its submissions")
async def get_group_endpoint(group_id: int):
    group = get_group_by_id(group_id)
    if not group:
        raise HTTPException(status_code=404, detail="Group not found.")
    submissions = get_submissions_for_group(group_id)
    for sub in submissions:
        sub["entities"] = get_entities_for_submission(sub["id"])
    group["submissions"] = submissions
    group["total_cost"] = round(sum(s.get("total_cost") or 0 for s in submissions), 6)
    source_path = get_group_source_xlsx_path(group_id)
    group["has_source_xlsx"] = bool(source_path and os.path.exists(source_path))
    return group


@app.delete("/groups/{group_id}", summary="Delete a group (submissions are un-grouped, not deleted)")
async def delete_group_endpoint(group_id: int):
    if not get_group_by_id(group_id):
        raise HTTPException(status_code=404, detail="Group not found.")
    delete_group(group_id)
    return {"status": "deleted", "group_id": group_id}


# ---------------------------------------------------------------------------
# Submissions endpoints
# ---------------------------------------------------------------------------
@app.get("/submissions", summary="List all graded submissions")
async def list_submissions():
    submissions = get_all_submissions()
    for sub in submissions:
        sub["entities"] = get_entities_for_submission(sub["id"])
    return {"submissions": submissions}


# ---------------------------------------------------------------------------
# GET /submissions/export — Excel download. Declared BEFORE /submissions/{int}
# so FastAPI doesn't reject "export" as an invalid int.
# ---------------------------------------------------------------------------
def _build_submissions_xlsx(submissions: list, title: str = "Submissions") -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = title[:31] or "Submissions"  # Excel sheet name limit

    headers = [
        "ID", "Group ID", "Team Name", "Bucket", "Source Type", "Source", "Submitted At",
        "Completeness (/5)", "Creativity (/5)", "Design (/5)", "Effectiveness (/5)",
        "Total (/20)", "Final Score (/5)",
        "Overall Feedback", "API Cost (USD)",
    ]
    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True)

    for s in submissions:
        total_20 = s.get("total_score") or 0
        final_5 = round(total_20 / 4.0, 2)
        ws.append([
            s.get("id"),
            s.get("group_id"),
            s.get("team_name", "") or "",
            s.get("bucket", "") or "",
            s.get("source_type", ""),
            s.get("source_value", ""),
            str(s.get("submitted_at", "")),
            s.get("completeness_score"),
            s.get("creativity_score"),
            s.get("design_score"),
            s.get("effectiveness_score"),
            total_20,
            final_5,
            s.get("overall_feedback", "") or "",
            round(s.get("total_cost") or 0, 4),
        ])

    widths = [6, 8, 22, 8, 10, 60, 20, 10, 10, 10, 10, 10, 12, 80, 12]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = w

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.read()


ENRICHED_HEADERS = [
    "AI Completeness (/5)", "AI Creativity (/5)", "AI Design (/5)", "AI Effectiveness (/5)",
    "AI Total (/20)", "AI Final (/5)",
    "AI Overall Feedback", "AI Submission ID", "AI Submitted At",
]


def _enrich_workbook_bytes(source_path: str, submissions: list) -> bytes:
    """Open the original workbook, append grading columns, write each submission into its excel_row_index."""
    wb = load_workbook(source_path)
    ws = wb.active

    # Append headers after the existing last column
    existing_width = ws.max_column
    for i, h in enumerate(ENRICHED_HEADERS):
        ws.cell(row=1, column=existing_width + 1 + i, value=h).font = Font(bold=True)

    # Set column widths for the new columns
    widths = [16, 16, 14, 16, 14, 14, 80, 12, 20]
    for i, w in enumerate(widths):
        ws.column_dimensions[ws.cell(row=1, column=existing_width + 1 + i).column_letter].width = w

    for s in submissions:
        row = s.get("excel_row_index")
        if not row or row < 2:
            continue  # skip submissions we can't position
        total_20 = s.get("total_score") or 0
        final_5 = round(total_20 / 4.0, 2)
        values = [
            s.get("completeness_score"),
            s.get("creativity_score"),
            s.get("design_score"),
            s.get("effectiveness_score"),
            total_20,
            final_5,
            s.get("overall_feedback", "") or "",
            s.get("id"),
            str(s.get("submitted_at", "")),
        ]
        for i, v in enumerate(values):
            ws.cell(row=row, column=existing_width + 1 + i, value=v)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.read()


@app.get("/groups/{group_id}/export/enriched", summary="Original xlsx with grading columns appended")
async def export_group_enriched(group_id: int):
    group = get_group_by_id(group_id)
    if not group:
        raise HTTPException(status_code=404, detail="Group not found.")
    source_path = get_group_source_xlsx_path(group_id)
    if not source_path or not os.path.exists(source_path):
        raise HTTPException(status_code=400, detail="No source Excel stored for this group. Re-run the batch with the Excel file attached.")

    submissions = get_submissions_for_group(group_id)
    content = _enrich_workbook_bytes(source_path, submissions)
    filename = f"skillslab_group_{group_id}_enriched.xlsx"
    return StreamingResponse(
        io.BytesIO(content),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


@app.get("/submissions/export", summary="Download submissions as .xlsx (optionally filtered by group)")
async def export_submissions(group_id: Optional[int] = None):
    if group_id is not None:
        if not get_group_by_id(group_id):
            raise HTTPException(status_code=404, detail="Group not found.")
        subs = get_submissions_for_group(group_id)
        title = f"Group {group_id}"
        filename = f"skillslab_group_{group_id}.xlsx"
    else:
        subs = get_all_submissions()
        title = "All Submissions"
        filename = "skillslab_submissions.xlsx"

    content = _build_submissions_xlsx(subs, title=title)
    return StreamingResponse(
        io.BytesIO(content),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


@app.get("/submissions/{submission_id}", summary="Get a single submission by ID")
async def get_submission(submission_id: int):
    from db.database import get_submission_by_id
    sub = get_submission_by_id(submission_id)
    if not sub:
        raise HTTPException(status_code=404, detail="Submission not found.")
    sub["entities"] = get_entities_for_submission(submission_id)
    return sub


# ---------------------------------------------------------------------------
# GET /health
# ---------------------------------------------------------------------------
@app.get("/health", summary="Health check + quota status")
async def health():
    ok, err, retry_after = check_quota()
    return {
        "status": "ok" if ok else "quota_exhausted",
        "error": err,
        "retry_after_seconds": retry_after,
    }
