#!/usr/bin/env python3
"""
YouTube Transcript Extractor
Extracts the title, upload date, and transcript from a YouTube video
and saves it to a Word (.docx) document.

Usage:
  python3 extract_transcript.py <YouTube URL> [output.docx]
  python3 extract_transcript.py <YouTube URL> [output.docx] --title "My Title" --date "2024-01-01"
"""

import sys
import re
import json
import argparse
import subprocess
from datetime import datetime
from pathlib import Path

import requests
from youtube_transcript_api import YouTubeTranscriptApi
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH


def get_video_id(url: str) -> str:
    """Extract video ID from a YouTube URL."""
    patterns = [
        r"(?:v=|youtu\.be/)([A-Za-z0-9_-]{11})",
        r"(?:embed/)([A-Za-z0-9_-]{11})",
    ]
    for pattern in patterns:
        match = re.search(pattern, url)
        if match:
            return match.group(1)
    raise ValueError(f"Could not extract video ID from URL: {url}")


def get_video_metadata(url: str) -> dict | None:
    """Fetch video title and upload date using yt-dlp. Returns None on failure."""
    print("Fetching video metadata via yt-dlp...")
    try:
        result = subprocess.run(
            ["yt-dlp", "--dump-json", "--no-playlist", "--skip-download", url],
            capture_output=True,
            text=True,
            timeout=60,
        )
        if result.returncode != 0:
            print(f"  yt-dlp failed: {result.stderr.strip()[:200]}")
            return None
        data = json.loads(result.stdout)
        title = data.get("title", "Unknown Title")
        upload_date_raw = data.get("upload_date", "")
        if upload_date_raw:
            upload_date = datetime.strptime(upload_date_raw, "%Y%m%d").strftime("%B %d, %Y")
        else:
            upload_date = "Unknown Date"
        return {
            "title": title,
            "upload_date": upload_date,
            "description": data.get("description", ""),
            "channel": data.get("uploader", data.get("channel", "")),
        }
    except Exception as exc:
        print(f"  Metadata fetch error: {exc}")
        return None


def _make_no_proxy_session() -> requests.Session:
    """Return a requests Session that bypasses any system proxy."""
    session = requests.Session()
    session.proxies = {"http": None, "https": None}
    # Also clear proxy env vars for this session
    for key in ("HTTP_PROXY", "HTTPS_PROXY", "http_proxy", "https_proxy"):
        session.proxies.pop(key, None)
    return session


def get_transcript(video_id: str) -> list[dict]:
    """Fetch transcript entries for the given video ID."""
    print("Fetching transcript...")
    import os
    # Temporarily clear proxy env vars so requests goes direct
    proxy_keys = ["HTTP_PROXY", "HTTPS_PROXY", "http_proxy", "https_proxy"]
    saved = {k: os.environ.pop(k, None) for k in proxy_keys}
    try:
        session = _make_no_proxy_session()
        api = YouTubeTranscriptApi(http_client=session)
        fetched = api.fetch(video_id)
    finally:
        for k, v in saved.items():
            if v is not None:
                os.environ[k] = v
    return [{"start": s.start, "duration": s.duration, "text": s.text} for s in fetched]


def format_timestamp(seconds: float) -> str:
    """Convert seconds to HH:MM:SS or MM:SS."""
    seconds = int(seconds)
    h = seconds // 3600
    m = (seconds % 3600) // 60
    s = seconds % 60
    if h:
        return f"{h}:{m:02d}:{s:02d}"
    return f"{m}:{s:02d}"


def build_docx(metadata: dict, transcript: list[dict], output_path: Path) -> None:
    """Build and save a Word document with metadata and transcript."""
    doc = Document()

    # ── Title ──────────────────────────────────────────────────
    title_para = doc.add_heading(metadata["title"], level=1)
    title_para.alignment = WD_ALIGN_PARAGRAPH.LEFT

    # ── Metadata block ─────────────────────────────────────────
    if metadata.get("channel"):
        meta = doc.add_paragraph()
        meta.add_run("Channel: ").bold = True
        meta.add_run(metadata["channel"])

    meta2 = doc.add_paragraph()
    meta2.add_run("Published: ").bold = True
    meta2.add_run(metadata["upload_date"])

    doc.add_paragraph()  # blank line

    # ── Description ────────────────────────────────────────────
    if metadata.get("description", "").strip():
        doc.add_heading("Description", level=2)
        for line in metadata["description"].splitlines():
            doc.add_paragraph(line)
        doc.add_paragraph()

    # ── Transcript ─────────────────────────────────────────────
    doc.add_heading("Transcript", level=2)

    for entry in transcript:
        ts = format_timestamp(entry["start"])
        text = entry["text"].strip()
        p = doc.add_paragraph(f"[{ts}]  {text}")
        p.paragraph_format.space_after = Pt(0)

    doc.save(output_path)
    print(f"Saved: {output_path}")


def main():
    parser = argparse.ArgumentParser(description="Extract YouTube transcript to Word doc")
    parser.add_argument("url", help="YouTube video URL")
    parser.add_argument("output", nargs="?", help="Output .docx filename (optional)")
    parser.add_argument("--title", help="Override video title (used when auto-fetch fails)")
    parser.add_argument("--date",  help="Override publish date (used when auto-fetch fails)")
    parser.add_argument("--channel", help="Override channel name")
    args = parser.parse_args()

    video_id = get_video_id(args.url)
    print(f"Video ID: {video_id}")

    # Try auto-fetching metadata; fall back to CLI overrides
    metadata = get_video_metadata(args.url)
    if metadata is None:
        print("  Falling back to provided/default metadata.")
        metadata = {
            "title": args.title or f"YouTube Video ({video_id})",
            "upload_date": args.date or "Unknown Date",
            "description": "",
            "channel": args.channel or "",
        }
    else:
        # Allow CLI overrides to take precedence
        if args.title:
            metadata["title"] = args.title
        if args.date:
            metadata["upload_date"] = args.date
        if args.channel:
            metadata["channel"] = args.channel

    # Build output filename
    safe_title = re.sub(r'[\\/*?:"<>|]', "", metadata["title"])[:80].strip()
    default_name = f"{safe_title}.docx"
    output_path = Path(args.output) if args.output else Path(default_name)

    transcript = get_transcript(video_id)

    build_docx(metadata, transcript, output_path)

    print("\nDone!")
    print(f"  Title   : {metadata['title']}")
    print(f"  Date    : {metadata['upload_date']}")
    print(f"  Entries : {len(transcript)}")
    print(f"  File    : {output_path.resolve()}")


if __name__ == "__main__":
    main()
