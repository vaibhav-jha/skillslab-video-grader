import subprocess
import os
import glob as globmod
import re
import hashlib
import urllib.request
import urllib.error
from urllib.parse import urlparse

VIDEOS_DIR = os.path.join(os.path.dirname(__file__), "..", "..", "data", "videos")


def normalize_url(url: str) -> str:
    """Canonicalize shortened YouTube links: youtu.be/ID[?params] -> youtube.com/watch?v=ID."""
    if not url:
        return url
    url = url.strip()
    m = re.match(r'https?://(?:www\.)?youtu\.be/([a-zA-Z0-9_-]+)(?:\?.*)?$', url)
    if m:
        return f"https://www.youtube.com/watch?v={m.group(1)}"
    return url


def _is_drive_folder(url: str) -> bool:
    return "drive.google.com/drive/folders/" in (url or "")


# Matches a GitHub repo page (optionally with ?tab=... or /tree/... or /blob/...), but not
# raw assets, gists, or user-attachment asset URLs.
_GITHUB_REPO_RE = re.compile(r'^https?://github\.com/([^/]+)/([^/?#]+)(?:[/?#].*)?$')


def _is_github_repo_url(url: str) -> bool:
    if not url:
        return False
    host_prefixes_to_skip = (
        "https://github.com/user-attachments/",
        "https://raw.githubusercontent.com/",
        "https://github.com/gist/",
    )
    if any(url.startswith(p) for p in host_prefixes_to_skip):
        return False
    m = _GITHUB_REPO_RE.match(url)
    if not m:
        return False
    # Avoid known non-repo routes.
    reserved = {"features", "marketplace", "settings", "sponsors", "topics", "trending", "about", "pricing"}
    return m.group(1).lower() not in reserved


def _find_video_in_github(github_url: str) -> str:
    """Fetch a public GitHub repo's README and return the first video URL referenced inside.
    Looks for YouTube, direct .mp4/.mov/.webm/.mkv, GitHub user-attachment videos, and Drive links."""
    m = _GITHUB_REPO_RE.match(github_url)
    if not m:
        raise RuntimeError(f"Could not parse owner/repo from {github_url}")
    owner, repo = m.group(1), m.group(2)

    api_url = f"https://api.github.com/repos/{owner}/{repo}/readme"
    req = urllib.request.Request(api_url, headers={
        "User-Agent": "SkillsLab",
        "Accept": "application/vnd.github.raw",
    })
    try:
        with urllib.request.urlopen(req, timeout=15) as resp:
            readme = resp.read().decode("utf-8", errors="ignore")
    except Exception as e:
        raise RuntimeError(f"Could not fetch README for {owner}/{repo}: {e}")

    patterns = [
        # YouTube (full or short form)
        r'https?://(?:www\.)?(?:youtube\.com/watch\?[^\s)\"\']*?v=[\w-]+|youtu\.be/[\w-]+)',
        # Direct video files
        r'https?://[^\s)\"\'<>]+\.(?:mp4|mov|webm|mkv|m4v)(?:\?[^\s)\"\'<>]*)?',
        # GitHub user-attachments (videos recorded + uploaded in GitHub UI)
        r'https?://github\.com/user-attachments/assets/[\w-]+',
        r'https?://user-images\.githubusercontent\.com/[\w/.-]+\.(?:mp4|mov|webm)',
        # Google Drive file links (often a demo video)
        r'https?://drive\.google\.com/file/d/[\w-]+(?:/[^\s)\"\'<>]*)?',
        r'https?://drive\.google\.com/open\?id=[\w-]+',
        # Google Drive folder
        r'https?://drive\.google\.com/drive/folders/[\w-]+',
        # cap.so
        r'https?://cap\.so/[^\s)\"\'<>]+',
        # Loom
        r'https?://(?:www\.)?loom\.com/share/[\w-]+',
    ]
    for pat in patterns:
        match = re.search(pat, readme, re.IGNORECASE)
        if match:
            return match.group(0)
    raise RuntimeError(
        f"No video link found in README of {owner}/{repo}. Searched for YouTube, Loom, cap.so, "
        "Drive, and direct video URLs. Team should add a demo link to the README."
    )


def resolve_url(url: str) -> str:
    """Resolve indirections a user might give us:
      - `youtu.be/ID` → canonical `youtube.com/watch?v=ID`
      - `github.com/owner/repo` (README) → first video link found inside the README
    Returns a URL that download_video / Gemini can actually handle.
    Does NOT download anything — purely resolves the reference.
    """
    if not url:
        return url
    url = normalize_url(url.strip())
    if _is_github_repo_url(url):
        extracted = _find_video_in_github(url)
        url = normalize_url(extracted)
    return url


def download_video(url):
    """Download a video from a URL. Tries yt-dlp first, falls back to direct HTTP.
    Special cases:
      - GitHub repo URL → fetch README, find a video link, continue.
      - Google Drive folder → download folder and pick the largest video file."""
    os.makedirs(VIDEOS_DIR, exist_ok=True)
    url = resolve_url(url)

    # Special case: Google Drive folder → download folder, pick video.
    if _is_drive_folder(url):
        return _download_drive_folder_video(url)

    # Try yt-dlp first (works for YouTube, Vimeo, Twitter, etc.)
    ytdlp_error = None
    try:
        return _download_with_ytdlp(url)
    except Exception as e:
        ytdlp_error = e

    # Fallback: try to find a direct video URL from the page, then download it
    try:
        video_url = _find_video_url(url)
        return _download_direct(video_url, url)
    except Exception as fallback_error:
        raise RuntimeError(
            f"All download methods failed.\n"
            f"yt-dlp: {ytdlp_error}\n"
            f"Fallback: {fallback_error}"
        )


def _download_drive_folder_video(folder_url: str) -> str:
    """Download a public Google Drive folder and return the path of the largest video file inside."""
    try:
        import gdown
    except ImportError:
        raise RuntimeError(
            "Drive folder downloads require the 'gdown' package. Install with: pip install gdown"
        )

    # Each folder download gets its own subdir under VIDEOS_DIR so files don't collide.
    folder_id = folder_url.rstrip("/").split("/")[-1].split("?")[0]
    output_dir = os.path.join(VIDEOS_DIR, f"drive_{folder_id}")
    os.makedirs(output_dir, exist_ok=True)

    try:
        paths = gdown.download_folder(
            url=folder_url,
            output=output_dir,
            quiet=True,
            use_cookies=False,
        )
    except Exception as e:
        raise RuntimeError(f"Drive folder fetch failed: {e}")

    if not paths:
        # gdown can succeed with an empty list if the folder has no files or is restricted.
        # Walk the output dir as a safety net.
        paths = []
        for root, _, files in os.walk(output_dir):
            for name in files:
                paths.append(os.path.join(root, name))

    video_exts = (".mp4", ".mov", ".avi", ".mkv", ".webm", ".m4v")
    videos = [p for p in paths if p and p.lower().endswith(video_exts) and os.path.exists(p)]
    if not videos:
        raise RuntimeError(
            f"Drive folder {folder_id} contained no video files "
            f"({', '.join(video_exts)}). Check that the folder is shared publicly and has a video."
        )

    videos.sort(key=lambda p: os.path.getsize(p), reverse=True)
    return videos[0]


def _download_with_ytdlp(url):
    output_template = os.path.join(VIDEOS_DIR, "%(title).50s.%(ext)s")

    result = subprocess.run(
        [
            "yt-dlp",
            "--format", "bestvideo[ext=mp4]+bestaudio[ext=m4a]/best[ext=mp4]/best",
            "--merge-output-format", "mp4",
            "--output", output_template,
            "--restrict-filenames",
            "--no-playlist",
            "--remote-components", "ejs:github",
            "--print", "after_move:filepath",
            url,
        ],
        capture_output=True,
        text=True,
        timeout=300,
    )

    if result.returncode != 0:
        raise RuntimeError(f"yt-dlp failed: {result.stderr}")

    # --print after_move:filepath outputs the final path (works for both new and existing files)
    for line in reversed(result.stdout.strip().split("\n")):
        line = line.strip()
        if line and os.path.exists(line):
            return line

    # Fallback: check stderr for "already been downloaded" messages
    already_match = re.search(r'\[download\] (.+) has already been downloaded', result.stderr + result.stdout)
    if already_match:
        path = already_match.group(1).strip()
        if os.path.exists(path):
            return path

    raise FileNotFoundError("yt-dlp completed but could not determine the output file path.")


def _find_video_url(page_url):
    """Scrape a page to find a direct video URL or follow known API patterns."""
    parsed = urlparse(page_url)

    # Cap.so: use their playlist API to get a direct MP4 redirect
    if "cap.so" in parsed.hostname:
        video_id = parsed.path.rstrip("/").split("/")[-1]
        api_url = f"https://cap.so/api/playlist?videoId={video_id}&videoType=mp4"
        req = urllib.request.Request(api_url, method="HEAD")
        req.add_header("User-Agent", "Mozilla/5.0")
        resp = urllib.request.urlopen(req)
        # The API returns a 302 redirect; urlopen follows it
        return resp.url

    # Generic: fetch the page HTML and look for video source URLs
    req = urllib.request.Request(page_url)
    req.add_header("User-Agent", "Mozilla/5.0")
    with urllib.request.urlopen(req, timeout=15) as resp:
        html = resp.read().decode("utf-8", errors="ignore")

    # Look for <video> or <source> tags, og:video meta, or direct .mp4 links
    patterns = [
        r'<source[^>]+src=["\']([^"\']+\.mp4[^"\']*)["\']',
        r'<video[^>]+src=["\']([^"\']+\.mp4[^"\']*)["\']',
        r'<meta[^>]+content=["\']([^"\']+\.mp4[^"\']*)["\'][^>]*property=["\']og:video',
        r'<meta[^>]+property=["\']og:video["\'][^>]*content=["\']([^"\']+\.mp4[^"\']*)["\']',
        r'"(https?://[^"]+\.mp4[^"]*)"',
    ]

    for pattern in patterns:
        match = re.search(pattern, html, re.IGNORECASE)
        if match:
            return match.group(1)

    raise RuntimeError(
        f"Could not find a downloadable video at {page_url}. "
        "Try providing a direct video file URL or a YouTube link."
    )


def _download_direct(video_url, original_url):
    """Download a video file from a direct URL."""
    # Generate a clean filename from the original URL
    url_hash = hashlib.md5(original_url.encode()).hexdigest()[:8]
    ext = ".mp4"
    for candidate in [".webm", ".mov", ".mkv"]:
        if candidate in video_url.lower():
            ext = candidate
            break
    filepath = os.path.join(VIDEOS_DIR, f"video_{url_hash}{ext}")

    req = urllib.request.Request(video_url)
    req.add_header("User-Agent", "Mozilla/5.0")
    with urllib.request.urlopen(req, timeout=120) as resp:
        with open(filepath, "wb") as f:
            while True:
                chunk = resp.read(1024 * 1024)  # 1MB chunks
                if not chunk:
                    break
                f.write(chunk)

    if not os.path.exists(filepath) or os.path.getsize(filepath) == 0:
        raise RuntimeError(f"Download produced an empty file from {video_url}")

    return filepath
