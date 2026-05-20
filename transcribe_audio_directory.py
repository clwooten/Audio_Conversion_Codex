#!/usr/bin/env python3
"""
Transcribe an audio directory with OpenAI's audio transcription API and build
a newest-first Word document.

The script reads OPENAI_API_KEY from a .env file in the audio directory, keeps a
manifest of processed files, and only sends new/changed audio to the API.
"""

from __future__ import annotations

import argparse
import datetime as dt
import hashlib
import json
import mimetypes
import os
from pathlib import Path
import re
import ssl
import sys
import time
import urllib.error
import urllib.request
import uuid

from docx import Document
from docx.enum.text import WD_BREAK
from docx.shared import Inches, Pt


AUDIO_EXTENSIONS = {
    ".flac",
    ".m4a",
    ".mp3",
    ".mp4",
    ".mpeg",
    ".mpga",
    ".oga",
    ".ogg",
    ".wav",
    ".webm",
}

MONTHS = {
    "jan": 1,
    "january": 1,
    "feb": 2,
    "february": 2,
    "mar": 3,
    "march": 3,
    "apr": 4,
    "april": 4,
    "awl": 4,  # Known title typo in the source folder.
    "may": 5,
    "jun": 6,
    "june": 6,
    "jul": 7,
    "july": 7,
    "aug": 8,
    "august": 8,
    "sep": 9,
    "sept": 9,
    "september": 9,
    "oct": 10,
    "october": 10,
    "nov": 11,
    "november": 11,
    "dec": 12,
    "december": 12,
}


def load_env(env_path: Path) -> dict[str, str]:
    values: dict[str, str] = {}
    if not env_path.exists():
        return values
    for raw_line in env_path.read_text(encoding="utf-8").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        value = value.strip().strip('"').strip("'")
        values[key.strip()] = value
    return values


def file_sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def infer_year(year_text: str) -> int:
    year = int(year_text)
    if year >= 100:
        return year
    current_two_digit = dt.date.today().year % 100
    return 2000 + year if year <= current_two_digit + 1 else 1900 + year


def parse_time(text: str) -> tuple[int, int]:
    match = re.search(r",\s*(\d{1,2})[_:](\d{2})\s*([AP]M)\b", text, re.IGNORECASE)
    if not match:
        return 0, 0
    hour = int(match.group(1))
    minute = int(match.group(2))
    meridiem = match.group(3).upper()
    if meridiem == "PM" and hour != 12:
        hour += 12
    if meridiem == "AM" and hour == 12:
        hour = 0
    return hour, minute


def format_display_date(value: dt.datetime, precision: str = "day") -> str:
    if precision == "month":
        return value.strftime("%B %Y")
    return f"{value.strftime('%B')} {value.day}, {value.year}"


def format_updated_at(value: dt.datetime) -> str:
    hour = value.hour % 12 or 12
    minute = f"{value.minute:02d}"
    meridiem = "AM" if value.hour < 12 else "PM"
    return f"{value.strftime('%B')} {value.day}, {value.year} at {hour}:{minute} {meridiem}"


def parse_date_from_title(filename: str) -> tuple[str | None, str, str]:
    stem = Path(filename).stem
    hour, minute = parse_time(stem)

    numeric = re.search(r"\b(\d{1,2})-(\d{1,2})-(\d{2,4})\b", stem)
    if numeric:
        month = int(numeric.group(1))
        day = int(numeric.group(2))
        year = infer_year(numeric.group(3))
        try:
            parsed = dt.datetime(year, month, day, hour, minute)
            return parsed.isoformat(timespec="minutes"), "day", format_display_date(parsed)
        except ValueError:
            return None, "invalid", "Unknown date"

    month_names = "|".join(sorted(MONTHS.keys(), key=len, reverse=True))
    named_day_year = re.search(
        rf"\b({month_names})\s+(\d{{1,2}}),?\s+(\d{{4}})\b",
        stem,
        re.IGNORECASE,
    )
    if named_day_year:
        month = MONTHS[named_day_year.group(1).lower()]
        day = int(named_day_year.group(2))
        year = int(named_day_year.group(3))
        try:
            parsed = dt.datetime(year, month, day, hour, minute)
            return parsed.isoformat(timespec="minutes"), "day", format_display_date(parsed)
        except ValueError:
            return None, "invalid", "Unknown date"

    named_month_year = re.search(
        rf"\b({month_names})\s+(\d{{4}})\b",
        stem,
        re.IGNORECASE,
    )
    if named_month_year:
        month = MONTHS[named_month_year.group(1).lower()]
        year = int(named_month_year.group(2))
        parsed = dt.datetime(year, month, 1, hour, minute)
        return parsed.isoformat(timespec="minutes"), "month", format_display_date(parsed, "month")

    return None, "unknown", "Unknown date"


def discover_audio_files(audio_dir: Path) -> list[Path]:
    return sorted(
        path
        for path in audio_dir.iterdir()
        if path.is_file() and path.suffix.lower() in AUDIO_EXTENSIONS
    )


def load_manifest(path: Path) -> dict:
    if not path.exists():
        return {"version": 1, "entries": {}}
    with path.open("r", encoding="utf-8") as handle:
        data = json.load(handle)
    data.setdefault("version", 1)
    data.setdefault("entries", {})
    return data


def save_manifest(path: Path, manifest: dict) -> None:
    tmp_path = path.with_suffix(path.suffix + ".tmp")
    with tmp_path.open("w", encoding="utf-8") as handle:
        json.dump(manifest, handle, indent=2, sort_keys=True)
        handle.write("\n")
    tmp_path.replace(path)


def encode_multipart(fields: dict[str, str], file_field: str, file_path: Path) -> tuple[bytes, str]:
    boundary = f"----codex-{uuid.uuid4().hex}"
    chunks: list[bytes] = []

    for name, value in fields.items():
        chunks.extend(
            [
                f"--{boundary}\r\n".encode(),
                f'Content-Disposition: form-data; name="{name}"\r\n\r\n'.encode(),
                str(value).encode("utf-8"),
                b"\r\n",
            ]
        )

    mime_type = mimetypes.guess_type(file_path.name)[0] or "application/octet-stream"
    chunks.extend(
        [
            f"--{boundary}\r\n".encode(),
            (
                f'Content-Disposition: form-data; name="{file_field}"; '
                f'filename="{file_path.name}"\r\n'
            ).encode(),
            f"Content-Type: {mime_type}\r\n\r\n".encode(),
            file_path.read_bytes(),
            b"\r\n",
            f"--{boundary}--\r\n".encode(),
        ]
    )
    return b"".join(chunks), boundary


def transcribe_file(api_key: str, file_path: Path, model: str) -> str:
    fields = {
        "model": model,
        "response_format": "json",
        "prompt": (
            "This is a single-speaker personal audio note. Transcribe faithfully. "
            "Use natural punctuation and sentence boundaries. Preserve wording."
        ),
    }
    body, boundary = encode_multipart(fields, "file", file_path)
    request = urllib.request.Request(
        "https://api.openai.com/v1/audio/transcriptions",
        data=body,
        headers={
            "Authorization": f"Bearer {api_key}",
            "Content-Type": f"multipart/form-data; boundary={boundary}",
            "Content-Length": str(len(body)),
        },
        method="POST",
    )
    context = ssl.create_default_context()
    with urllib.request.urlopen(request, timeout=600, context=context) as response:
        payload = json.loads(response.read().decode("utf-8"))
    text = payload.get("text")
    if not isinstance(text, str) or not text.strip():
        return ""
    return text.strip()


def paragraphize(text: str, max_sentences: int = 5, max_chars: int = 800) -> list[str]:
    cleaned = re.sub(r"\s+", " ", text).strip()
    if not cleaned:
        return []
    sentences = re.split(r"(?<=[.!?])\s+(?=[A-Z0-9\"'])", cleaned)
    paragraphs: list[str] = []
    current: list[str] = []
    current_chars = 0
    for sentence in sentences:
        sentence = sentence.strip()
        if not sentence:
            continue
        current.append(sentence)
        current_chars += len(sentence) + 1
        if len(current) >= max_sentences or current_chars >= max_chars:
            paragraphs.append(" ".join(current))
            current = []
            current_chars = 0
    if current:
        paragraphs.append(" ".join(current))
    return paragraphs or [cleaned]


def sort_key(entry: dict) -> tuple[dt.datetime, str]:
    parsed = entry.get("parsed_datetime")
    if parsed:
        try:
            return dt.datetime.fromisoformat(parsed), entry.get("filename", "")
        except ValueError:
            pass
    return dt.datetime.min, entry.get("filename", "")


def style_document(document: Document) -> None:
    section = document.sections[0]
    section.top_margin = Inches(1)
    section.right_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1)
    section.header_distance = Inches(0.492)
    section.footer_distance = Inches(0.492)

    styles = document.styles
    normal = styles["Normal"]
    normal.font.name = "Arial"
    normal.font.size = Pt(11)
    normal.paragraph_format.space_after = Pt(8)
    normal.paragraph_format.line_spacing = 1.15

    title = styles["Title"]
    title.font.name = "Arial"
    title.font.size = Pt(24)
    title.font.bold = True
    title.paragraph_format.space_after = Pt(10)

    for style_name, size, before, after in [
        ("Heading 1", 16, 18, 8),
        ("Heading 2", 14, 14, 6),
        ("Heading 3", 12, 10, 4),
    ]:
        style = styles[style_name]
        style.font.name = "Arial"
        style.font.size = Pt(size)
        style.font.bold = True
        style.paragraph_format.space_before = Pt(before)
        style.paragraph_format.space_after = Pt(after)


def build_docx(manifest: dict, output_path: Path, audio_dir: Path) -> None:
    document = Document()
    style_document(document)

    document.add_paragraph("Audio Transcriptions", style="Title")
    subtitle = document.add_paragraph()
    subtitle.add_run(f"Source folder: {audio_dir}").italic = True
    generated = document.add_paragraph()
    generated.add_run(f"Updated: {format_updated_at(dt.datetime.now())}").italic = True

    entries = list(manifest.get("entries", {}).values())
    entries.sort(key=sort_key, reverse=True)

    for index, entry in enumerate(entries):
        if index:
            paragraph = document.add_paragraph()
            paragraph.add_run().add_break(WD_BREAK.PAGE)

        title = entry.get("filename", "Untitled")
        display_date = entry.get("display_date", "Unknown date")
        precision = entry.get("date_precision", "unknown")
        heading = document.add_paragraph(style="Heading 1")
        heading.add_run(f"{display_date} - {title}")

        meta = document.add_paragraph(style="Heading 3")
        meta.add_run("Date parsed from title: ").bold = True
        meta.add_run(display_date if precision != "unknown" else "Unknown")
        if precision == "month":
            meta.add_run(" (month only)")
        elif precision == "unknown":
            meta.add_run("; sorted below dated recordings")

        transcript = entry.get("transcript", "").strip()
        for paragraph_text in paragraphize(transcript):
            document.add_paragraph(paragraph_text)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    document.save(output_path)


def update_manifest(
    audio_dir: Path,
    manifest_path: Path,
    output_path: Path,
    api_key: str,
    model: str,
    limit: int | None,
) -> tuple[int, int]:
    manifest = load_manifest(manifest_path)
    entries_by_hash = manifest.setdefault("entries", {})
    audio_files = discover_audio_files(audio_dir)
    processed = 0
    skipped = 0

    for audio_file in audio_files:
        stat = audio_file.stat()
        digest = file_sha256(audio_file)
        existing = entries_by_hash.get(digest)
        if existing and existing.get("size") == stat.st_size:
            existing["source_path"] = str(audio_file)
            existing["filename"] = audio_file.name
            skipped += 1
            continue

        if limit is not None and processed >= limit:
            continue

        parsed_datetime, precision, display_date = parse_date_from_title(audio_file.name)
        print(f"Transcribing {audio_file.name}", flush=True)
        attempts = 0
        while True:
            attempts += 1
            try:
                transcript = transcribe_file(api_key, audio_file, model)
                break
            except urllib.error.HTTPError as error:
                detail = error.read().decode("utf-8", errors="replace")
                if attempts >= 3:
                    raise RuntimeError(f"API error for {audio_file.name}: {detail}") from error
                time.sleep(2 * attempts)
            except urllib.error.URLError:
                if attempts >= 3:
                    raise
                time.sleep(2 * attempts)

        entries_by_hash[digest] = {
            "sha256": digest,
            "source_path": str(audio_file),
            "filename": audio_file.name,
            "size": stat.st_size,
            "modified_time": dt.datetime.fromtimestamp(stat.st_mtime).isoformat(timespec="seconds"),
            "parsed_datetime": parsed_datetime,
            "date_precision": precision,
            "display_date": display_date,
            "transcribed_at": dt.datetime.now().isoformat(timespec="seconds"),
            "model": model,
            "transcription_warning": (
                "No speech detected or no transcript text returned."
                if not transcript.strip()
                else None
            ),
            "transcript": transcript.strip() or "[No speech detected or no transcript text returned.]",
        }
        processed += 1
        save_manifest(manifest_path, manifest)

    build_docx(manifest, output_path, audio_dir)
    return processed, skipped


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("audio_dir", type=Path)
    parser.add_argument("--manifest", type=Path)
    parser.add_argument("--output", type=Path)
    parser.add_argument("--model", default="gpt-4o-transcribe")
    parser.add_argument("--limit", type=int, default=None, help="Transcribe at most N new files.")
    args = parser.parse_args()

    audio_dir = args.audio_dir.expanduser().resolve()
    if not audio_dir.is_dir():
        print(f"Not a directory: {audio_dir}", file=sys.stderr)
        return 2

    env = load_env(audio_dir / ".env")
    api_key = env.get("OPENAI_API_KEY") or os.environ.get("OPENAI_API_KEY")
    if not api_key:
        print("OPENAI_API_KEY not found in .env or environment.", file=sys.stderr)
        return 2

    manifest_path = args.manifest or audio_dir / "transcription_manifest.json"
    output_path = args.output or audio_dir / "Audio Transcriptions.docx"
    processed, skipped = update_manifest(
        audio_dir=audio_dir,
        manifest_path=manifest_path,
        output_path=output_path,
        api_key=api_key,
        model=args.model,
        limit=args.limit,
    )
    print(f"Processed {processed} new/changed audio file(s); skipped {skipped} already transcribed file(s).")
    print(f"Word document: {output_path}")
    print(f"Manifest: {manifest_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
