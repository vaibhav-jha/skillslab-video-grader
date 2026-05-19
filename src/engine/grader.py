from google import genai
from google.genai import types
import json
import re
import os
import time

# Weights for the four rubric dimensions. Must sum to 1.0.
# Rationale: for an AI PoC submission, working delivery + real-world impact matter most;
# design polish is least critical at the PoC stage.
RUBRIC_WEIGHTS = {
    "completeness":  0.25,  # did they actually build a working PoC on IBM tech?
    "effectiveness": 0.25,  # does the solution address a real, high-priority problem and scale?
    "creativity":    0.25,  # differentiation and novelty
    "design":        0.25,  # UX / adoption readiness
}


RUBRIC = """
You are an expert evaluator for IBM SkillsBuild University projects. Analyze the video submission and score it on four dimensions.

Score each dimension on a continuous scale from 0.00 to 5.00 — **use two decimal places** (e.g. 3.75, 4.20, 2.85). Do NOT round to halves or integers unless the true score genuinely falls on one.

## 1. Completeness and Feasibility (/5)
- How feasible is the solution?
- How fully has the idea been thought-out and planned?
- How complete is the proof-of-concept submitted?
- How clear is the application of IBM technology (watsonx.ai, watsonx Orchestrate, Langflow, Granite, Docling)?

## 2. Creativity and Innovation (/5)
- How unique and original is the approach in applying AI technology?
- Is the solution differentiated in the market?

## 3. Design and Usability (/5)
- How good is the design, user experience, and ease of use?
- How quickly could it be put to use in real-world scenarios?
- How easily could it be adopted by target users?

## 4. Effectiveness and Efficiency (/5)
- Does the solution address a high priority and relevant issue?
- Does it achieve its goal effectively and efficiently?
- Can it achieve a measurable impact?
- Does it have potential to scale?

## Expected Project Content
The video should cover:
- Problem Statement (industry problem, significance)
- Target User and Pain Points
- Solution Overview (proposed solution, value delivery)
- Architectural Diagram (component interactions)
- Ethical/responsible AI considerations
- Demo or Simulation

## Feedback style
For each dimension, state **concisely** (1–2 sentences, ~30 words max) WHY points were deducted — i.e. what specifically kept the score below 5.00. Lead with the biggest deduction reason. Be concrete and cite evidence from the video ("no architecture diagram shown", "demo cut off mid-flow", "no IBM technology named"). Do NOT restate what the team did well. If the score IS 5.00, write exactly: "Full marks — no deductions."

The `overall` field: 1–2 sentences summarizing the top 1–2 improvements that would most raise the score.

Respond with ONLY valid JSON in this exact format (no markdown fences). Do NOT include a "total" key — the system computes a weighted total itself:
{
    "scores": {
        "completeness":  <float 0.00-5.00, 2 decimals>,
        "creativity":    <float 0.00-5.00, 2 decimals>,
        "design":        <float 0.00-5.00, 2 decimals>,
        "effectiveness": <float 0.00-5.00, 2 decimals>
    },
    "feedback": {
        "completeness":  "<why points were deducted from Completeness & Feasibility, 1-2 sentences>",
        "creativity":    "<why points were deducted from Creativity & Innovation, 1-2 sentences>",
        "design":        "<why points were deducted from Design & Usability, 1-2 sentences>",
        "effectiveness": "<why points were deducted from Effectiveness & Efficiency, 1-2 sentences>",
        "overall":       "<1-2 sentences naming the top improvements that would most raise the score>"
    }
}
"""

_client = None


def get_client():
    global _client
    if _client is None:
        api_key = os.environ.get("GEMINI_API_KEY")
        if not api_key:
            raise ValueError("GEMINI_API_KEY environment variable is not set.")
        _client = genai.Client(api_key=api_key)
    return _client


def check_quota():
    """Preflight check: send a tiny request to verify quota is available.
    Returns (ok: bool, error_message: str | None, retry_after: float | None).
    """
    client = get_client()
    try:
        client.models.generate_content(
            model="gemini-2.5-flash",
            contents="Reply with the single word: OK",
            config=types.GenerateContentConfig(
                temperature=0.0,
                max_output_tokens=5,
            ),
        )
        return True, None, None
    except Exception as e:
        error_str = str(e)
        if "429" in error_str or "RESOURCE_EXHAUSTED" in error_str:
            retry_after = _extract_retry_delay(error_str)
            return False, "Gemini API quota exhausted.", retry_after
        # Other errors (auth, network) — surface them
        return False, f"Gemini API error: {error_str}", None


def _extract_retry_delay(error_str):
    """Parse the retry delay from a 429 error message."""
    match = re.search(r"retry in ([\d.]+)s", error_str, re.IGNORECASE)
    if match:
        return float(match.group(1))
    match = re.search(r"retryDelay.*?'(\d+)s'", error_str)
    if match:
        return float(match.group(1))
    return 60.0  # default fallback


def upload_video_to_gemini(video_path):
    """Upload a video file to Gemini and wait for processing."""
    client = get_client()

    mime_type = "video/mp4"
    ext_map = {".webm": "video/webm", ".mov": "video/quicktime",
               ".avi": "video/x-msvideo", ".mkv": "video/x-matroska"}
    for ext, mt in ext_map.items():
        if video_path.endswith(ext):
            mime_type = mt
            break

    video_file = client.files.upload(file=video_path, config={"mime_type": mime_type})

    while video_file.state == "PROCESSING":
        time.sleep(2)
        video_file = client.files.get(name=video_file.name)

    if video_file.state == "FAILED":
        raise ValueError(f"Video processing failed: {video_file.state}")

    return video_file


def delete_video_from_gemini(video_file):
    """Clean up an uploaded file."""
    try:
        get_client().files.delete(name=video_file.name)
    except Exception:
        pass


def _parse_json_response(text):
    """Extract JSON from a response that may contain markdown fences or minor corruption.
    Falls back to json_repair for near-miss JSON (unescaped newlines, trailing commas, etc.)."""
    if not text:
        raise ValueError("Empty response from model.")
    text = text.strip()

    # 1. Direct parse
    try:
        return json.loads(text)
    except json.JSONDecodeError:
        pass

    # 2. Strip markdown code fences
    match = re.search(r"```(?:json)?\s*\n?(.*?)\n?```", text, re.DOTALL)
    if match:
        fenced = match.group(1).strip()
        try:
            return json.loads(fenced)
        except json.JSONDecodeError:
            text = fenced  # continue with repair attempts on the unfenced block

    # 3. Extract the outermost {...} block (handles prose before/after the JSON)
    obj_match = re.search(r"\{.*\}", text, re.DOTALL)
    candidate = obj_match.group(0) if obj_match else text

    # 4. json_repair — tolerates unescaped newlines, trailing commas, single quotes, etc.
    try:
        from json_repair import repair_json
        repaired = repair_json(candidate, return_objects=True)
        if isinstance(repaired, (dict, list)):
            return repaired
    except Exception:
        pass

    raise ValueError(f"Could not parse JSON from response: {text[:400]}")


# Gemini 2.5 Flash pricing (per 1M tokens, USD)
# Source: https://ai.google.dev/gemini-api/docs/pricing
PRICING = {
    "input_text_image_video": 0.30,   # text/image/video input
    "input_audio": 1.00,              # audio input
    "output": 2.50,                   # output (includes thinking tokens)
}


def _calculate_cost(usage_metadata):
    """Calculate dollar cost from Gemini usage metadata."""
    if not usage_metadata:
        return {"input_tokens": 0, "output_tokens": 0, "thinking_tokens": 0, "total_cost": 0.0}

    input_tokens = usage_metadata.prompt_token_count or 0
    output_tokens = usage_metadata.candidates_token_count or 0
    thinking_tokens = usage_metadata.thoughts_token_count or 0

    # Break down input by modality for accurate pricing
    audio_input_tokens = 0
    other_input_tokens = input_tokens
    if usage_metadata.prompt_tokens_details:
        for detail in usage_metadata.prompt_tokens_details:
            if detail.modality and "AUDIO" in str(detail.modality).upper():
                audio_input_tokens += detail.token_count or 0
        other_input_tokens = input_tokens - audio_input_tokens

    input_cost = (
        (other_input_tokens / 1_000_000) * PRICING["input_text_image_video"]
        + (audio_input_tokens / 1_000_000) * PRICING["input_audio"]
    )
    # Output cost covers both regular output and thinking tokens
    total_output = output_tokens + thinking_tokens
    output_cost = (total_output / 1_000_000) * PRICING["output"]

    return {
        "input_tokens": input_tokens,
        "output_tokens": output_tokens,
        "thinking_tokens": thinking_tokens,
        "total_cost": round(input_cost + output_cost, 6),
    }


def _make_video_part(video_source):
    """Create a Gemini content Part from either an uploaded file or a URL string."""
    if isinstance(video_source, str):
        return types.Part.from_uri(file_uri=video_source, mime_type="video/mp4")
    else:
        return types.Part.from_uri(file_uri=video_source.uri, mime_type=video_source.mime_type)


def _call_gemini(video_source, prompt, temperature=0.2, retries=2, on_status=None):
    """Call Gemini with a video and prompt. Returns (parsed_json, cost_info)."""
    client = get_client()
    video_part = _make_video_part(video_source)
    last_error = None

    for attempt in range(retries):
        try:
            response = client.models.generate_content(
                model="gemini-2.5-flash",
                contents=[video_part, prompt],
                config=types.GenerateContentConfig(temperature=temperature),
            )
            parsed = _parse_json_response(response.text)
            cost = _calculate_cost(response.usage_metadata)
            return parsed, cost
        except Exception as e:
            last_error = e
            error_str = str(e)
            is_rate_limit = "429" in error_str or "RESOURCE_EXHAUSTED" in error_str

            if attempt < retries - 1:
                if is_rate_limit:
                    wait = _extract_retry_delay(error_str)
                    if on_status:
                        on_status(f"Rate limited. Waiting {wait:.0f}s before retry...")
                    time.sleep(wait)
                else:
                    time.sleep(3)
            elif is_rate_limit:
                wait = _extract_retry_delay(error_str)
                raise RuntimeError(
                    f"Gemini API quota exhausted. Please retry in ~{wait:.0f} seconds, "
                    f"or upgrade your plan at https://ai.google.dev/pricing"
                ) from e

    raise last_error


def _build_context_preamble(context):
    """Build a context block the team authored (problem statement, written statement, etc.)."""
    if not context:
        return ""
    parts = []
    if context.get("team_name"):
        parts.append(f"Team name: {context['team_name']}")
    if context.get("bucket"):
        parts.append(f"Submission bucket (reference only; do NOT let this bias grading): {context['bucket']}")
    if context.get("problem_statement"):
        parts.append(f"Problem & Solution statement (authored by the team):\n{context['problem_statement']}")
    if context.get("written_statement"):
        parts.append(f"Written project statement (authored by the team):\n{context['written_statement']}")
    if context.get("optional_poc_link"):
        parts.append(f"Proof-of-concept link (for reference, you cannot open it): {context['optional_poc_link']}")
    if not parts:
        return ""
    return (
        "## Author-provided context\n"
        "Use the following as additional grounding. The VIDEO is still the primary source of evidence — "
        "use this context only to resolve ambiguity, confirm claims, or verify that the demo matches the stated problem.\n\n"
        + "\n\n".join(parts)
        + "\n\n---\n\n"
    )


def grade_video(video_source, context=None, on_status=None):
    """Grade a video. Returns (scores, feedback, cost_info).
    Computes a weighted total from the four dimension scores (see RUBRIC_WEIGHTS).
    `scores` keys: completeness, creativity, design, effectiveness (each 0-5, 2 decimals), total (weighted, out of 20).
    `feedback` keys are always present — missing/None values are normalized to ""."""
    prompt = _build_context_preamble(context) + RUBRIC
    result, cost = _call_gemini(video_source, prompt, temperature=0.2, on_status=on_status)
    raw_scores = result.get("scores", {}) or {}
    raw_feedback = result.get("feedback", {}) or {}

    # Clamp to [0, 5] and round to 2 decimals for the four dimensions
    scores = {}
    for k in ("completeness", "creativity", "design", "effectiveness"):
        v = raw_scores.get(k)
        try:
            v = float(v) if v is not None else 0.0
        except (TypeError, ValueError):
            v = 0.0
        scores[k] = round(max(0.0, min(5.0, v)), 2)

    # Weighted total (weights sum to 1 → weighted score in [0, 5]; multiply by 4 for legacy /20 scale)
    weighted_5 = sum(scores[k] * RUBRIC_WEIGHTS[k] for k in RUBRIC_WEIGHTS)
    scores["total"] = round(weighted_5 * 4.0, 2)

    # Feedback — guarantee every expected key exists so downstream code never KeyErrors.
    feedback = {}
    for k in ("completeness", "creativity", "design", "effectiveness", "overall"):
        v = raw_feedback.get(k)
        feedback[k] = str(v).strip() if v is not None else ""

    return scores, feedback, cost
