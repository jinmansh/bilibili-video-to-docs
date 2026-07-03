---
name: bilibili-video-to-docs
description: Convert Bilibili video links, BVIDs, local subtitle files, or existing ASR JSON into Chinese raw transcripts, verbatim dialogue documents, and feature interview drafts using the repository's Python CLI. Use when Codex needs to run or guide this Bilibili-to-DOCX/Markdown workflow, inspect generated transcript artifacts, reuse ASR segments, or choose between offline and OpenAI-compatible LLM feature-article generation.
---

# Bilibili Video To Docs

## Workflow

Work from the repository root that contains `bilibili_video_to_docs.py`.

1. Ask the user for the video link/BVID, host name, guest name, and desired output prefix if any are missing.
2. Run a metadata preflight before long work:

```powershell
python .\bilibili_video_to_docs.py "B站链接或BV号" --output-prefix "输出名" --fetch-only
```

3. Generate documents:

```powershell
python .\bilibili_video_to_docs.py "B站链接或BV号" --host "主持人" --guest "嘉宾" --output-prefix "输出名"
```

4. Report final files under `outputs/` and intermediate files under `work/<输出名>/`.

## Input Variants

- Use `--from-subtitle <path>` with `--no-fetch` for local `.json`, `.srt`, or `.vtt` subtitles.
- Use `--from-asr <path>` with `--no-fetch` to reuse an existing `asr_segments.json`.
- Use `--cookies <cookies.txt>` only when the video needs a Bilibili login state.
- Use `--install-asr` when `faster-whisper` is unavailable and the video has no public subtitles.

## Feature Interview Modes

- Default to `--feature-engine offline`; it is local and deterministic enough for first drafts.
- Use `--feature-engine llm` only when the user explicitly wants LLM rewriting and understands transcript text will be sent to the configured API.
- For LLM mode, set `OPENAI_API_KEY`, optionally `OPENAI_BASE_URL` and `OPENAI_MODEL`, or pass the matching CLI flags.

## Speaker Handling

Treat speaker labels as simple metadata, not diarization. Use:

- `--speaker-mode qa` for host questions and guest answers.
- `--speaker-mode single` for single-speaker videos.
- `--speaker-mode unknown` when labels should stay generic.

## Validation

After changes or before handoff, run:

```powershell
python -m py_compile .\bilibili_video_to_docs.py
python -m unittest discover -s tests
```

Do not upload `outputs/`, `work/`, `.tmp_asr_pkgs/`, `.tmp_hf_cache/`, audio files, generated Word documents, or private cookies.
