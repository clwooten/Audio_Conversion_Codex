# Audio Directory Transcriber

Transcribe a folder of audio files with OpenAI's `gpt-4o-transcribe` model and rebuild a newest-first Word document.

The script is designed for ad hoc updates: add audio files to a directory, run the command again, and only new or changed files are sent to the OpenAI API. A local manifest tracks completed transcriptions so reruns do not duplicate entries or repeat API work.

## Features

- Reads `OPENAI_API_KEY` from a `.env` file in the audio directory.
- Supports common audio formats including `.m4a`, `.mp3`, `.wav`, `.webm`, `.flac`, and `.ogg`.
- Parses dates from mixed filename formats such as `1-15-13.m4a`, `Aug 24 2015 Note.m4a`, and `Dream Dec 2014.m4a`.
- Builds `Audio Transcriptions.docx` with the newest dated recordings at the top.
- Keeps undated recordings in the document, sorted below dated entries.
- Stores transcript state in `transcription_manifest.json`.

## Setup

Install the Python dependency:

```bash
python3 -m pip install -r requirements.txt
```

Create a `.env` file in the audio directory:

```bash
OPENAI_API_KEY=sk-your-key-here
```

Do not commit `.env`, audio files, generated transcripts, manifests, or Word documents.

## Usage

```bash
python3 transcribe_audio_directory.py /path/to/audio-directory
```

By default, the script writes:

- `/path/to/audio-directory/Audio Transcriptions.docx`
- `/path/to/audio-directory/transcription_manifest.json`

You can override those paths:

```bash
python3 transcribe_audio_directory.py /path/to/audio-directory \
  --output /path/to/output.docx \
  --manifest /path/to/transcription_manifest.json
```

Run a small test batch:

```bash
python3 transcribe_audio_directory.py /path/to/audio-directory --limit 1
```

## Notes

The script uploads audio files to OpenAI's audio transcription API. It does not print the API key or store it in the manifest or Word document.
