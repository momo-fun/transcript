#!/usr/bin/env python3
"""
YouTube Transcript Extractor
Extracts the title, upload date, and transcript from up to 10 YouTube videos
and appends each one to a single Word (.docx) file.

Usage:
  python3 extract_transcript.py <URL1> [URL2 ... URL10] [--output transcripts.docx]
  python3 extract_transcript.py <URL> --title "My Title" --date "2024-01-01"
"""

import os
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
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


def get_video_id(url: str) -> str:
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
    session = requests.Session()
    session.proxies = {"http": None, "https": None}
    return session


def get_transcript(video_id: str) -> list[dict]:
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
    return [{"text": s.text} for s in fetched]


def _add_page_break(doc: Document) -> None:
    """Insert a page break between videos."""
    para = doc.add_paragraph()
    run = para.add_run()
    br = OxmlElement("w:br")
    br.set(qn("w:type"), "page")
    run._r.append(br)


def append_video_to_doc(doc: Document, metadata: dict, transcript: list[dict]) -> None:
    """Append one video's content (title, date, transcript) to an open Document."""
    # Title
    title_para = doc.add_heading(metadata["title"], level=1)
    title_para.alignment = WD_ALIGN_PARAGRAPH.LEFT

    # Channel + date
    if metadata.get("channel"):
        p = doc.add_paragraph()
        p.add_run("Channel: ").bold = True
        p.add_run(metadata["channel"])

    p = doc.add_paragraph()
    p.add_run("Published: ").bold = True
    p.add_run(metadata["upload_date"])

    doc.add_paragraph()  # blank line

    # Description
    if metadata.get("description", "").strip():
        doc.add_heading("Description", level=2)
        for line in metadata["description"].splitlines():
            doc.add_paragraph(line)
        doc.add_paragraph()

    # Transcript (no timestamps)
    doc.add_heading("Transcript", level=2)
    for entry in transcript:
        p = doc.add_paragraph(entry["text"].strip())
        p.paragraph_format.space_after = Pt(2)


def main():
    parser = argparse.ArgumentParser(
        description="Extract YouTube transcripts (up to 10 URLs) into one Word doc"
    )
    parser.add_argument("urls", nargs="+", metavar="URL", help="YouTube video URL(s), max 10")
    parser.add_argument("--output", "-o", default="transcripts.docx", help="Output .docx file (default: transcripts.docx)")
    parser.add_argument("--title", help="Override title (single-video mode only)")
    parser.add_argument("--date",  help="Override publish date (single-video mode only)")
    parser.add_argument("--channel", help="Override channel name (single-video mode only)")
    args = parser.parse_args()

    if len(args.urls) > 10:
        print("Error: maximum 10 URLs at a time.")
        sys.exit(1)

    output_path = Path(args.output)

    # Load existing doc to append, or start fresh
    if output_path.exists():
        doc = Document(output_path)
        print(f"Appending to existing file: {output_path}")
    else:
        doc = Document()
        print(f"Creating new file: {output_path}")

    results = []
    for i, url in enumerate(args.urls, 1):
        print(f"\n[{i}/{len(args.urls)}] {url}")
        try:
            video_id = get_video_id(url)
        except ValueError as e:
            print(f"  Skipping — {e}")
            results.append((url, False, str(e)))
            continue

        print(f"  Video ID: {video_id}")
        print("  Fetching metadata...")
        metadata = get_video_metadata(url)
        if metadata is None:
            metadata = {
                "title": args.title or f"YouTube Video ({video_id})",
                "upload_date": args.date or "Unknown Date",
                "description": "",
                "channel": args.channel or "",
            }
        elif len(args.urls) == 1:
            if args.title:   metadata["title"]       = args.title
            if args.date:    metadata["upload_date"]  = args.date
            if args.channel: metadata["channel"]      = args.channel

        print("  Fetching transcript...")
        try:
            transcript = get_transcript(video_id)
        except Exception as e:
            print(f"  Transcript failed: {e}")
            results.append((url, False, str(e)))
            continue

        # Add a page break before each video except the very first item in a new doc
        if len(doc.paragraphs) > 0 and any(p.text for p in doc.paragraphs):
            _add_page_break(doc)

        append_video_to_doc(doc, metadata, transcript)
        doc.save(output_path)
        print(f"  Saved → {output_path.resolve()}")
        results.append((url, True, metadata["title"]))

    # Summary
    print("\n" + "=" * 60)
    print(f"Output file: {output_path.resolve()}")
    print(f"{'#':<4} {'Status':<8} Title / Error")
    print("-" * 60)
    for i, (url, ok, info) in enumerate(results, 1):
        status = "OK" if ok else "FAILED"
        print(f"{i:<4} {status:<8} {info}")


if __name__ == "__main__":
    main()
