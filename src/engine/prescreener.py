import subprocess
import os
import tempfile
import json
import re
import time

from google import genai
from google.genai import types
from .grader import get_client, _parse_json_response, _extract_retry_delay

# Flash Lite pricing (per 1M tokens, USD)
LITE_PRICING = {
    "input_text_image_video": 0.10,
    "input_audio": 0.30,
    "output": 0.40,
}

PRESCREEN_PROMPT = """
You are a pre-screening evaluator for IBM SkillsBuild University project submissions.

You will receive the audio track from a video submission. Based on what you hear, determine whether this submission is worth a full detailed review.

A submission QUALIFIES for full review if it covers at least 3 of these 6 topics:
1. A clear problem statement (industry problem being addressed)
2. Target users and their pain points
3. A proposed solution using IBM technologies (watsonx.ai, watsonx Orchestrate, Langflow, Granite, Docling)
4. An architectural overview or how components work together
5. Ethical/responsible AI considerations
6. A demo or walkthrough of the solution

A submission DOES NOT QUALIFY if:
- It is unrelated to a technology project (e.g., music, personal vlog, random content)
- It has no meaningful spoken content or is mostly silence/noise
- It does not mention any problem, solution, or technology

Also provide:
1. A **full transcript** of everything spoken in the audio (as accurate as possible, preserving the speaker's words).
2. A brief **transcript summary** of the key points discussed.

Respond with ONLY valid JSON (no markdown fences):
{
    "qualifies": true or false,
    "topics_found": ["list of topics covered from the 6 above"],
    "topics_missing": ["list of topics NOT covered"],
    "reason": "brief explanation of why it qualifies or not",
    "transcript": "full verbatim transcript of the audio",
    "transcript_summary": "2-3 sentence summary of what was discussed"
}
"""


def extract_audio(video_path):
    """Extract audio from a video file as a small opus file for cheap processing."""
    audio_path = os.path.join(tempfile.mkdtemp(), "audio.ogg")
    result = subprocess.run(
        [
            "ffmpeg", "-i", video_path,
            "-vn",                    # no video
            "-acodec", "libopus",     # opus codec (small files)
            "-b:a", "32k",            # low bitrate — speech is fine at 32k
            "-ar", "16000",           # 16kHz sample rate
            "-ac", "1",               # mono
            "-y",                     # overwrite
            audio_path,
        ],
        capture_output=True,
        text=True,
        timeout=120,
    )
    if result.returncode != 0:
        raise RuntimeError(f"ffmpeg audio extraction failed: {result.stderr}")
    return audio_path


def _calculate_lite_cost(usage_metadata):
    """Calculate cost using Flash Lite pricing."""
    if not usage_metadata:
        return {"input_tokens": 0, "output_tokens": 0, "thinking_tokens": 0, "total_cost": 0.0}

    input_tokens = usage_metadata.prompt_token_count or 0
    output_tokens = usage_metadata.candidates_token_count or 0
    thinking_tokens = usage_metadata.thoughts_token_count or 0

    audio_input_tokens = 0
    other_input_tokens = input_tokens
    if usage_metadata.prompt_tokens_details:
        for detail in usage_metadata.prompt_tokens_details:
            if detail.modality and "AUDIO" in str(detail.modality).upper():
                audio_input_tokens += detail.token_count or 0
        other_input_tokens = input_tokens - audio_input_tokens

    input_cost = (
        (other_input_tokens / 1_000_000) * LITE_PRICING["input_text_image_video"]
        + (audio_input_tokens / 1_000_000) * LITE_PRICING["input_audio"]
    )
    total_output = output_tokens + thinking_tokens
    output_cost = (total_output / 1_000_000) * LITE_PRICING["output"]

    return {
        "input_tokens": input_tokens,
        "output_tokens": output_tokens,
        "thinking_tokens": thinking_tokens,
        "total_cost": round(input_cost + output_cost, 6),
    }


TRANSCRIBE_PROMPT = """
Transcribe the audio verbatim. Include all spoken words as accurately as possible.

Respond with ONLY valid JSON (no markdown fences):
{
    "transcript": "full verbatim transcript of the audio"
}
"""


def transcribe_video(video_path, on_status=None):
    """
    Extract audio from a video and transcribe it with Flash Lite.
    Returns (transcript_text, cost_info).
    """
    if on_status:
        on_status("Extracting audio track for transcription...")
    audio_path = extract_audio(video_path)

    client = get_client()
    audio_file = client.files.upload(file=audio_path, config={"mime_type": "audio/ogg"})
    while audio_file.state == "PROCESSING":
        time.sleep(1)
        audio_file = client.files.get(name=audio_file.name)

    last_error = None
    for attempt in range(2):
        try:
            response = client.models.generate_content(
                model="gemini-2.5-flash-lite",
                contents=[
                    types.Part.from_uri(file_uri=audio_file.uri, mime_type=audio_file.mime_type),
                    TRANSCRIBE_PROMPT,
                ],
                config=types.GenerateContentConfig(temperature=0.1),
            )
            result = _parse_json_response(response.text)
            cost = _calculate_lite_cost(response.usage_metadata)

            try:
                client.files.delete(name=audio_file.name)
                os.remove(audio_path)
            except Exception:
                pass

            return result.get("transcript", ""), cost
        except Exception as e:
            last_error = e
            error_str = str(e)
            if "429" in error_str or "RESOURCE_EXHAUSTED" in error_str:
                wait = _extract_retry_delay(error_str)
                if on_status:
                    on_status(f"Rate limited. Waiting {wait:.0f}s...")
                time.sleep(wait)
            elif attempt < 1:
                time.sleep(3)

    raise last_error


def prescreen_video(video_path, on_status=None):
    """
    Extract audio from a video and run a cheap pre-screen with Flash Lite.
    Returns (prescreen_result_dict, cost_info).
    """
    if on_status:
        on_status("Extracting audio track...")
    audio_path = extract_audio(video_path)
    audio_size_kb = os.path.getsize(audio_path) / 1024
    if on_status:
        on_status(f"Audio extracted ({audio_size_kb:.0f} KB). Running pre-screen...")

    client = get_client()

    # Upload audio file
    audio_file = client.files.upload(file=audio_path, config={"mime_type": "audio/ogg"})
    while audio_file.state == "PROCESSING":
        time.sleep(1)
        audio_file = client.files.get(name=audio_file.name)

    last_error = None
    for attempt in range(2):
        try:
            response = client.models.generate_content(
                model="gemini-2.5-flash-lite",
                contents=[
                    types.Part.from_uri(file_uri=audio_file.uri, mime_type=audio_file.mime_type),
                    PRESCREEN_PROMPT,
                ],
                config=types.GenerateContentConfig(temperature=0.1),
            )
            result = _parse_json_response(response.text)
            cost = _calculate_lite_cost(response.usage_metadata)

            # Clean up
            try:
                client.files.delete(name=audio_file.name)
                os.remove(audio_path)
            except Exception:
                pass

            return result, cost
        except Exception as e:
            last_error = e
            error_str = str(e)
            if "429" in error_str or "RESOURCE_EXHAUSTED" in error_str:
                wait = _extract_retry_delay(error_str)
                if on_status:
                    on_status(f"Rate limited. Waiting {wait:.0f}s...")
                time.sleep(wait)
            elif attempt < 1:
                time.sleep(3)

    raise last_error
