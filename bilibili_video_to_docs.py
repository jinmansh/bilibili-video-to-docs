from __future__ import annotations

import argparse
import json
import math
import os
import re
import shutil
import subprocess
import sys
import time
import urllib.error
import urllib.request
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


ROOT = Path(__file__).resolve().parent
ASR_PACKAGES = ROOT / ".tmp_asr_pkgs"
HF_CACHE = ROOT / ".tmp_hf_cache"
DEFAULT_OUTPUT_DIR = ROOT / "outputs"
DEFAULT_WORK_ROOT = ROOT / "work"
DEFAULT_OPENAI_BASE_URL = "https://api.openai.com/v1"
DEFAULT_OPENAI_MODEL = "gpt-4o-mini"
DEFAULT_USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/125.0 Safari/537.36"
)


@dataclass
class Segment:
    start: float
    end: float
    text: str


@dataclass
class Turn:
    speaker: str
    start: float
    end: float
    text: str


def sanitize_filename(value: str, fallback: str = "bilibili_video") -> str:
    value = re.sub(r"[<>:\"/\\|?*\x00-\x1f]", "_", value).strip(" ._")
    value = re.sub(r"\s+", "_", value)
    return (value[:80].strip(" ._") or fallback)


def default_work_dir(prefix: str) -> Path:
    return DEFAULT_WORK_ROOT / prefix


def extract_bvid(text: str | None) -> str | None:
    if not text:
        return None
    match = re.search(r"BV[0-9A-Za-z]{10}", text)
    return match.group(0) if match else None


def normalize_url(url_or_bvid: str | None, *, allow_resolve: bool = True) -> tuple[str | None, str | None]:
    bvid = extract_bvid(url_or_bvid)
    if bvid:
        return bvid, f"https://www.bilibili.com/video/{bvid}/"
    if not url_or_bvid or not allow_resolve:
        return None, None
    req = urllib.request.Request(url_or_bvid, headers={"User-Agent": DEFAULT_USER_AGENT})
    with urllib.request.urlopen(req, timeout=30) as resp:
        final_url = resp.geturl()
    bvid = extract_bvid(final_url)
    if not bvid:
        raise RuntimeError(f"could not resolve BVID from {url_or_bvid!r}; final URL was {final_url!r}")
    return bvid, f"https://www.bilibili.com/video/{bvid}/"


def load_cookies_header(cookies_path: Path | None) -> str | None:
    if not cookies_path:
        return None
    parts: list[str] = []
    for raw in cookies_path.read_text("utf-8", errors="ignore").splitlines():
        line = raw.strip()
        if not line or line.startswith("#"):
            continue
        fields = line.split("\t")
        if len(fields) >= 7:
            domain, _, _, _, _, name, value = fields[:7]
            if "bilibili" in domain or "b23.tv" in domain:
                parts.append(f"{name}={value}")
        elif "=" in line and not line.lower().startswith(("expires=", "path=", "domain=")):
            parts.append(line.split(";", 1)[0])
    return "; ".join(parts) if parts else None


def request_json(url: str, *, referer: str | None = None, cookies: str | None = None) -> dict:
    headers = {
        "User-Agent": DEFAULT_USER_AGENT,
        "Accept": "application/json,text/plain,*/*",
    }
    if referer:
        headers["Referer"] = referer
    if cookies:
        headers["Cookie"] = cookies
    req = urllib.request.Request(url, headers=headers)
    with urllib.request.urlopen(req, timeout=60) as resp:
        return json.loads(resp.read().decode("utf-8"))


def download_file(url: str, out_path: Path, *, referer: str, cookies: str | None = None) -> None:
    headers = {
        "User-Agent": DEFAULT_USER_AGENT,
        "Referer": referer,
        "Origin": "https://www.bilibili.com",
        "Accept": "*/*",
    }
    if cookies:
        headers["Cookie"] = cookies
    req = urllib.request.Request(url, headers=headers)
    with urllib.request.urlopen(req, timeout=120) as resp:
        total = int(resp.headers.get("Content-Length") or 0)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        written = 0
        last_print = time.time()
        with out_path.open("wb") as fh:
            while True:
                chunk = resp.read(1024 * 1024)
                if not chunk:
                    break
                fh.write(chunk)
                written += len(chunk)
                if time.time() - last_print >= 5:
                    if total:
                        print(f"downloaded {written / 1024 / 1024:.1f}/{total / 1024 / 1024:.1f} MB", flush=True)
                    else:
                        print(f"downloaded {written / 1024 / 1024:.1f} MB", flush=True)
                    last_print = time.time()


def fetch_metadata(bvid: str, *, cookies: str | None = None) -> dict:
    referer = f"https://www.bilibili.com/video/{bvid}/"
    view = request_json(f"https://api.bilibili.com/x/web-interface/view?bvid={bvid}", referer=referer, cookies=cookies)
    if view.get("code") != 0:
        raise RuntimeError(f"Bilibili view API failed: {view}")
    data = view["data"]
    cid = data["cid"]
    player = request_json(
        f"https://api.bilibili.com/x/player/v2?bvid={bvid}&cid={cid}",
        referer=referer,
        cookies=cookies,
    )
    playurl = request_json(
        f"https://api.bilibili.com/x/player/playurl?bvid={bvid}&cid={cid}&fnval=16&fourk=1&qn=16",
        referer=referer,
        cookies=cookies,
    )
    audio_list = (playurl.get("data") or {}).get("dash", {}).get("audio") or []
    audio = sorted(audio_list, key=lambda item: item.get("bandwidth") or 0)[0] if audio_list else None
    return {
        "bvid": bvid,
        "url": referer,
        "title": data.get("title") or bvid,
        "desc": data.get("desc") or "",
        "owner": (data.get("owner") or {}).get("name") or "",
        "aid": data.get("aid"),
        "cid": cid,
        "duration": data.get("duration"),
        "pages": data.get("pages") or [],
        "subtitle": (player.get("data") or {}).get("subtitle") or {},
        "audio": {
            "id": audio.get("id") if audio else None,
            "bandwidth": audio.get("bandwidth") if audio else None,
            "codecs": audio.get("codecs") if audio else None,
            "base_url": (audio.get("baseUrl") or audio.get("base_url")) if audio else None,
        },
    }


def subtitle_items(metadata: dict) -> list[dict]:
    sub = metadata.get("subtitle") or {}
    return sub.get("subtitles") or sub.get("list") or []


def fetch_public_subtitle(metadata: dict, work_dir: Path, *, cookies: str | None = None) -> list[Segment]:
    items = subtitle_items(metadata)
    if not items:
        return []
    item = items[0]
    url = item.get("subtitle_url") or item.get("url")
    if not url:
        return []
    if url.startswith("//"):
        url = "https:" + url
    data = request_json(url, referer=metadata["url"], cookies=cookies)
    work_dir.mkdir(parents=True, exist_ok=True)
    (work_dir / "subtitle_raw.json").write_text(json.dumps(data, ensure_ascii=False, indent=2), "utf-8")
    segments = []
    for row in data.get("body") or []:
        text = normalize_text(row.get("content") or "")
        if text:
            segments.append(Segment(float(row.get("from") or 0), float(row.get("to") or 0), text))
    return segments


def fmt_time(seconds: float) -> str:
    seconds = max(0, float(seconds))
    h = int(seconds // 3600)
    m = int((seconds % 3600) // 60)
    s = int(seconds % 60)
    ms = int(round((seconds - math.floor(seconds)) * 1000))
    return f"{h:02d}:{m:02d}:{s:02d}.{ms:03d}"


def add_asr_packages() -> None:
    if ASR_PACKAGES.exists():
        sys.path.insert(0, str(ASR_PACKAGES))
    HF_CACHE.mkdir(exist_ok=True)
    os.environ.setdefault("HF_HOME", str(HF_CACHE))
    os.environ.setdefault("HUGGINGFACE_HUB_CACHE", str(HF_CACHE / "hub"))


def install_asr_dependencies() -> None:
    ASR_PACKAGES.mkdir(exist_ok=True)
    cmd = [
        sys.executable,
        "-m",
        "pip",
        "install",
        "--target",
        str(ASR_PACKAGES),
        "--cache-dir",
        str(ROOT / ".tmp_pip_cache"),
        "faster-whisper==1.1.1",
        "requests",
    ]
    subprocess.run(cmd, check=True)


def transcribe_audio(audio_path: Path, model_name: str, out_json: Path, raw_txt: Path) -> list[Segment]:
    add_asr_packages()
    try:
        from faster_whisper import WhisperModel
    except ModuleNotFoundError as exc:
        raise RuntimeError("faster-whisper is not installed. Re-run with --install-asr, or provide --from-asr/--from-subtitle.") from exc

    model = WhisperModel(model_name, device="cpu", compute_type="int8")
    segments_iter, info = model.transcribe(
        str(audio_path),
        language="zh",
        task="transcribe",
        beam_size=5,
        vad_filter=True,
        vad_parameters={"min_silence_duration_ms": 500},
        condition_on_previous_text=True,
        word_timestamps=False,
    )
    segments: list[Segment] = []
    raw_txt.parent.mkdir(parents=True, exist_ok=True)
    out_json.parent.mkdir(parents=True, exist_ok=True)
    with raw_txt.open("w", encoding="utf-8") as raw_fh:
        raw_fh.write(
            "# 原始转写稿\n"
            f"# audio={audio_path.name}\n"
            f"# language={info.language} probability={info.language_probability:.3f} duration={info.duration:.1f}s\n\n"
        )
        for idx, seg in enumerate(segments_iter, start=1):
            text = normalize_text(seg.text)
            if not text:
                continue
            segments.append(Segment(float(seg.start), float(seg.end), text))
            raw_fh.write(f"[{fmt_time(seg.start)} --> {fmt_time(seg.end)}] {text}\n")
            if idx % 10 == 0:
                raw_fh.flush()
            if idx % 50 == 0:
                print(f"transcribed {idx} segments, at {fmt_time(seg.end)}", flush=True)
    write_segments_json(segments, out_json, info={
        "language": getattr(info, "language", None),
        "language_probability": getattr(info, "language_probability", None),
        "duration": getattr(info, "duration", None),
    })
    return segments


def normalize_text(text: str) -> str:
    text = re.sub(r"\s+", "", (text or "").strip())
    for filler in ["呃", "嗯"]:
        text = re.sub(rf"^{filler}+[，,。 ]*", "", text)
    text = re.sub(r"(就是){2,}", "就是", text)
    text = re.sub(r"(然后){2,}", "然后", text)
    text = re.sub(r"(对吧){2,}", "对吧", text)
    return text


def is_question(text: str) -> bool:
    if len(text) > 180:
        return False
    terms = ["吗", "呢", "什么", "怎么", "为什么", "是不是", "会不会", "有没有", "多少", "如何", "可以讲", "想问"]
    return any(term in text for term in terms)


def punctuate(text: str, question: bool = False) -> str:
    text = normalize_text(text)
    text = text.replace("，，", "，").replace("。。", "。")
    if not text:
        return text
    if not text.endswith(("。", "？", "！")):
        text += "？" if question or is_question(text) else "。"
    return text


def load_segments_json(path: Path) -> list[Segment]:
    data = json.loads(path.read_text("utf-8"))
    rows = data.get("segments") if isinstance(data, dict) else data
    segments = []
    for row in rows or []:
        text = normalize_text(row.get("text") or row.get("content") or "")
        if text:
            segments.append(Segment(float(row.get("start") or row.get("from") or 0), float(row.get("end") or row.get("to") or 0), text))
    return segments


def load_subtitle_file(path: Path) -> list[Segment]:
    if path.suffix.lower() == ".json":
        data = json.loads(path.read_text("utf-8"))
        body = data.get("body") if isinstance(data, dict) else data
        return [
            Segment(float(row.get("from") or row.get("start") or 0), float(row.get("to") or row.get("end") or 0), normalize_text(row.get("content") or row.get("text") or ""))
            for row in body
            if normalize_text(row.get("content") or row.get("text") or "")
        ]
    text = path.read_text("utf-8")
    segments: list[Segment] = []
    blocks = re.split(r"\n\s*\n", text.strip())
    for block in blocks:
        lines = [line.strip() for line in block.splitlines() if line.strip()]
        time_line = next((line for line in lines if "-->" in line), None)
        if not time_line:
            continue
        start, end = parse_subtitle_time_range(time_line)
        content = normalize_text("".join(line for line in lines if "-->" not in line and not line.isdigit()))
        if content:
            segments.append(Segment(start, end, content))
    return segments


def parse_subtitle_time_range(line: str) -> tuple[float, float]:
    left, right = line.split("-->", 1)
    return parse_timestamp(left), parse_timestamp(right.split()[0])


def parse_timestamp(value: str) -> float:
    value = value.strip().replace(",", ".")
    parts = value.split(":")
    if len(parts) == 3:
        h, m, s = parts
        return int(h) * 3600 + int(m) * 60 + float(s)
    if len(parts) == 2:
        m, s = parts
        return int(m) * 60 + float(s)
    return float(value)


def write_segments_json(segments: list[Segment], path: Path, info: dict | None = None) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    data = {
        "info": info or {},
        "segments": [
            {"id": idx, "start": seg.start, "end": seg.end, "text": seg.text}
            for idx, seg in enumerate(segments, start=1)
        ],
    }
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), "utf-8")


def write_raw_transcript(segments: list[Segment], path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    lines = ["# 原始转写稿", ""]
    for seg in segments:
        lines.append(f"[{fmt_time(seg.start)} --> {fmt_time(seg.end)}] {seg.text}")
    path.write_text("\n".join(lines) + "\n", "utf-8")


def segments_to_turns(segments: list[Segment], *, host: str, guest: str, speaker_mode: str) -> list[Turn]:
    if not segments:
        return []
    raw: list[Turn] = []
    buf: list[Segment] = []

    def flush() -> None:
        nonlocal buf
        if not buf:
            return
        text = punctuate("".join(seg.text for seg in buf))
        speaker = infer_speaker(text, host=host, guest=guest, speaker_mode=speaker_mode)
        raw.append(Turn(speaker, buf[0].start, buf[-1].end, text))
        buf = []

    for seg in segments:
        if buf:
            gap = seg.start - buf[-1].end
            text_so_far = "".join(item.text for item in buf)
            if gap >= 1.15 or (gap >= 0.45 and len(text_so_far) >= 90) or len(text_so_far) >= 170:
                flush()
        buf.append(seg)
    flush()
    return merge_turns(raw)


def infer_speaker(text: str, *, host: str, guest: str, speaker_mode: str) -> str:
    if speaker_mode == "unknown":
        return "说话人"
    if speaker_mode == "single":
        return guest
    return host if is_question(text) else guest


def merge_turns(turns: list[Turn]) -> list[Turn]:
    merged: list[Turn] = []
    for turn in turns:
        if merged and merged[-1].speaker == turn.speaker and len(merged[-1].text) + len(turn.text) < 260:
            prev = merged[-1]
            prev.end = turn.end
            prev.text = punctuate(prev.text.rstrip("。？！") + "。" + turn.text)
        else:
            merged.append(turn)
    return merged


def extract_summary(turns: list[Turn], *, max_chars: int = 1000) -> list[str]:
    keywords = ["AI", "行业", "成本", "版权", "学习", "判断", "创作", "工具", "价值", "替代", "风险", "经验"]
    candidates: list[tuple[int, str]] = []
    for turn in turns:
        parts = re.split(r"[。？！]", turn.text)
        for part in parts:
            part = part.strip()
            if 24 <= len(part) <= 95:
                score = sum(1 for keyword in keywords if keyword in part)
                if score:
                    candidates.append((score, punctuate(part)))
    candidates.sort(key=lambda item: (-item[0], len(item[1])))
    selected: list[str] = []
    seen = set()
    total = 0
    for _, text in candidates:
        key = text[:18]
        if key in seen:
            continue
        if total + len(text) > max_chars:
            continue
        selected.append(text)
        seen.add(key)
        total += len(text)
        if len(selected) >= 8:
            break
    return selected or ["本视频围绕核心问题展开，讨论了实践流程、行业变化、工具边界和从业者判断。"]


def build_transcript_markdown(metadata: dict, turns: list[Turn], *, host: str, guest: str, output_title: str) -> str:
    lines = [
        f"# {output_title}逐字对话稿",
        "",
        f"视频标题：{metadata.get('title') or output_title}",
        f"视频来源：{metadata.get('url') or ''}",
        f"UP 主：{metadata.get('owner') or ''}",
        "",
        "## 说话人说明",
        "",
        f"- {host}：主持人或主要提问者；如未提供真实姓名，为自动标注。",
        f"- {guest}：嘉宾或主要回答者；如未提供真实姓名，为自动标注。",
        "- 本稿由字幕或音频自动转写后整理，少量短应答、交叉对话和专有名词可能仍需人工复核。",
        "",
        "## 逐字对话稿正文",
        "",
    ]
    for turn in turns:
        lines.append(f"{turn.speaker}：{turn.text}")
        lines.append("")
    lines.extend(["## 内容要点总结", ""])
    for item in extract_summary(turns):
        lines.append(f"- {item}")
    lines.append("")
    return "\n".join(lines)


def qna_pairs(turns: list[Turn], *, host: str, guest: str) -> list[tuple[str, str]]:
    pairs: list[tuple[str, str]] = []
    pending_q: str | None = None
    answer_parts: list[str] = []
    for turn in turns:
        if turn.speaker == host:
            if pending_q and answer_parts:
                pairs.append((pending_q, "".join(answer_parts)))
            pending_q = turn.text
            answer_parts = []
        elif pending_q:
            answer_parts.append(turn.text)
            if len("".join(answer_parts)) >= 450:
                pairs.append((pending_q, "".join(answer_parts)))
                pending_q = None
                answer_parts = []
    if pending_q and answer_parts:
        pairs.append((pending_q, "".join(answer_parts)))
    return pairs


def build_feature_article(metadata: dict, turns: list[Turn], *, host: str, guest: str, min_chars: int, max_chars: int) -> list[tuple[str, str]]:
    title = metadata.get("title") or "这场访谈"
    desc = metadata.get("desc") or ""
    article: list[tuple[str, str]] = [
        ("lead", f"这是一份根据 B站视频《{title}》整理的专题访谈稿。原视频由逐字转写稿整理而来，保留提问与回答的基本结构，并压缩重复表达。"),
        ("lead", desc[:220] if desc else "访谈围绕视频中的核心问题展开，讨论行业实践、工具变化、价值判断和从业者选择。"),
    ]
    pairs = qna_pairs(turns, host=host, guest=guest)
    if not pairs:
        chunks = [turn.text for turn in turns if len(turn.text) >= 40]
        pairs = [(f"能否谈谈这一部分的核心问题？", text) for text in chunks]

    section_titles = ["一、问题的起点", "二、实际工作如何变化", "三、工具、风险与边界", "四、人的价值与未来选择"]
    section_every = max(1, math.ceil(max(1, len(pairs)) / len(section_titles)))
    char_count = sum(len(text) for _, text in article)
    used_sections = 0
    for idx, (question, answer) in enumerate(pairs):
        if idx % section_every == 0 and used_sections < len(section_titles):
            article.append(("section", section_titles[used_sections]))
            used_sections += 1
        question = punctuate(question, question=True)
        answer = trim_text(punctuate(answer), max_len=650)
        article.append(("q", question))
        article.append(("a", answer))
        char_count += len(question) + len(answer)
        if char_count >= min_chars and char_count >= max_chars * 0.92:
            break
    if char_count < min_chars:
        for turn in turns:
            if len(turn.text) < 60:
                continue
            article.append(("a", trim_text(turn.text, max_len=500)))
            char_count += len(turn.text)
            if char_count >= min_chars:
                break
    return article


def build_feature_article_with_llm(
    metadata: dict,
    turns: list[Turn],
    *,
    host: str,
    guest: str,
    min_chars: int,
    max_chars: int,
    api_key: str | None,
    base_url: str,
    model: str,
    max_input_chars: int,
) -> list[tuple[str, str]]:
    if not api_key:
        raise RuntimeError("LLM mode requires OPENAI_API_KEY or --openai-api-key.")
    transcript = turns_to_llm_input(turns, max_chars=max_input_chars)
    payload = build_llm_payload(
        metadata,
        transcript,
        host=host,
        guest=guest,
        min_chars=min_chars,
        max_chars=max_chars,
        model=model,
    )
    content = call_openai_chat_completion(payload, api_key=api_key, base_url=base_url)
    article = parse_llm_feature_article(content, host=host, guest=guest)
    if not article:
        raise RuntimeError("LLM response did not contain a usable feature interview article.")
    return article


def turns_to_llm_input(turns: list[Turn], *, max_chars: int) -> str:
    lines: list[str] = []
    total = 0
    truncated = False
    for turn in turns:
        line = f"[{fmt_time(turn.start)}] {turn.speaker}：{turn.text}"
        projected = total + len(line) + 1
        if projected > max_chars:
            truncated = True
            break
        lines.append(line)
        total = projected
    if truncated:
        lines.append("[内容因 --llm-max-input-chars 限制被截断。]")
    return "\n".join(lines)


def build_llm_payload(
    metadata: dict,
    transcript: str,
    *,
    host: str,
    guest: str,
    min_chars: int,
    max_chars: int,
    model: str,
) -> dict:
    title = metadata.get("title") or "B站视频"
    desc = metadata.get("desc") or ""
    url = metadata.get("url") or ""
    system_prompt = (
        "你是中文专题访谈稿编辑。根据逐字稿整理采访稿，保留问答结构，"
        "压缩重复表达，不编造逐字稿外的事实。只输出 JSON。"
    )
    user_prompt = f"""
请把下面的 B站视频逐字稿整理成 {min_chars}-{max_chars} 字中文专题访谈稿。

要求：
- 输出 JSON 数组，每个元素形如 {{"kind": "lead|section|q|a", "text": "文本"}}。
- kind=lead 表示导语段；kind=section 表示一级小标题；kind=q 表示提问；kind=a 表示回答。
- q/a 的 text 不要包含说话人姓名，程序会自动添加“{host}：”和“{guest}：”。
- 保留提问/回答结构，删去明显口癖和重复，但不要改变观点。
- 不要输出 Markdown，不要输出解释文字。

视频标题：{title}
视频链接：{url}
视频简介：{desc[:1000]}
主持人/提问者：{host}
嘉宾/回答者：{guest}

逐字稿：
{transcript}
""".strip()
    return {
        "model": model,
        "messages": [
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": user_prompt},
        ],
        "temperature": 0.3,
        "max_tokens": max(2048, min(12000, max_chars * 2)),
    }


def call_openai_chat_completion(payload: dict, *, api_key: str, base_url: str) -> str:
    url = base_url.rstrip("/") + "/chat/completions"
    body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
    req = urllib.request.Request(
        url,
        data=body,
        headers={
            "Authorization": f"Bearer {api_key}",
            "Content-Type": "application/json",
            "Accept": "application/json",
        },
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=180) as resp:
            data = json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as exc:
        detail = exc.read().decode("utf-8", errors="ignore")
        raise RuntimeError(f"LLM request failed with HTTP {exc.code}: {detail[:1000]}") from exc
    except urllib.error.URLError as exc:
        raise RuntimeError(f"LLM request failed: {exc.reason}") from exc
    try:
        return data["choices"][0]["message"]["content"]
    except (KeyError, IndexError, TypeError) as exc:
        raise RuntimeError(f"LLM response has unexpected shape: {data}") from exc


def parse_llm_feature_article(content: str, *, host: str, guest: str) -> list[tuple[str, str]]:
    cleaned = content.strip()
    fence = re.match(r"^```(?:json)?\s*(.*?)\s*```$", cleaned, flags=re.S)
    if fence:
        cleaned = fence.group(1).strip()
    try:
        data = json.loads(cleaned)
    except json.JSONDecodeError:
        return parse_markdown_like_feature_article(cleaned, host=host, guest=guest)
    rows = data.get("article") if isinstance(data, dict) else data
    article: list[tuple[str, str]] = []
    for row in rows or []:
        if not isinstance(row, dict):
            continue
        kind = str(row.get("kind") or "").strip().lower()
        text = normalize_text(str(row.get("text") or ""))
        if kind in {"lead", "section", "q", "a"} and text:
            article.append((kind, text))
    return article


def parse_markdown_like_feature_article(content: str, *, host: str, guest: str) -> list[tuple[str, str]]:
    article: list[tuple[str, str]] = []
    for raw in content.splitlines():
        line = raw.strip()
        if not line:
            continue
        if line.startswith("## "):
            article.append(("section", normalize_text(line[3:])))
        elif line.startswith("# "):
            continue
        elif line.startswith(f"{host}：") or line.startswith(f"{host}:"):
            article.append(("q", normalize_text(strip_speaker_prefix(line, host))))
        elif line.startswith(f"{guest}：") or line.startswith(f"{guest}:"):
            article.append(("a", normalize_text(strip_speaker_prefix(line, guest))))
        else:
            article.append(("lead", normalize_text(line)))
    return [(kind, text) for kind, text in article if text]


def strip_speaker_prefix(line: str, speaker: str) -> str:
    for sep in ("：", ":"):
        prefix = speaker + sep
        if line.startswith(prefix):
            return line[len(prefix) :].strip()
    return line


def trim_text(text: str, *, max_len: int) -> str:
    if len(text) <= max_len:
        return text
    cut = text[:max_len]
    last = max(cut.rfind("。"), cut.rfind("？"), cut.rfind("！"))
    return cut[: last + 1] if last > max_len * 0.55 else cut.rstrip("，、") + "。"


def configure_transcript_doc(doc: Document) -> None:
    section = doc.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)
    section.header_distance = Inches(0.492)
    section.footer_distance = Inches(0.492)
    normal = doc.styles["Normal"]
    normal.font.name = "Arial"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Arial")
    normal.font.size = Pt(11)
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(8)
    normal.paragraph_format.line_spacing = 1.15
    for name, size, before, after, color in [
        ("Heading 1", 20, 20, 6, "000000"),
        ("Heading 2", 16, 18, 6, "000000"),
    ]:
        style = doc.styles[name]
        style.font.name = "Arial"
        style._element.rPr.rFonts.set(qn("w:eastAsia"), "Arial")
        style.font.size = Pt(size)
        style.font.bold = False
        style.font.color.rgb = RGBColor.from_string(color)
        style.paragraph_format.space_before = Pt(before)
        style.paragraph_format.space_after = Pt(after)
        style.paragraph_format.line_spacing = 1.15


def set_run_font(run, *, east_asia: str = "Microsoft YaHei", latin: str = "Calibri", size: int | None = None, bold: bool | None = None, color: str | None = None) -> None:
    run.font.name = latin
    run._element.rPr.rFonts.set(qn("w:ascii"), latin)
    run._element.rPr.rFonts.set(qn("w:hAnsi"), latin)
    run._element.rPr.rFonts.set(qn("w:eastAsia"), east_asia)
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if color is not None:
        run.font.color.rgb = RGBColor.from_string(color)


def markdown_to_docx(markdown_text: str, path: Path) -> None:
    doc = Document()
    configure_transcript_doc(doc)
    lines = markdown_text.splitlines()
    for idx, line in enumerate(lines):
        if not line.strip():
            continue
        if line.startswith("# "):
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(3)
            run = p.add_run(line[2:])
            set_run_font(run, east_asia="Arial", latin="Arial", size=26)
        elif line.startswith("## "):
            doc.add_heading(line[3:], level=1)
        elif line.startswith("- "):
            p = doc.add_paragraph(style="List Bullet")
            p.paragraph_format.space_after = Pt(4)
            set_run_font(p.add_run(line[2:]), east_asia="Arial", latin="Arial")
        elif "：" in line and idx > 8:
            speaker, text = line.split("：", 1)
            p = doc.add_paragraph()
            r1 = p.add_run(speaker + "：")
            set_run_font(r1, east_asia="Arial", latin="Arial", bold=True)
            set_run_font(p.add_run(text), east_asia="Arial", latin="Arial")
        else:
            p = doc.add_paragraph()
            set_run_font(p.add_run(line), east_asia="Arial", latin="Arial")
    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(path)


def configure_feature_doc(doc: Document) -> None:
    section = doc.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)
    section.header_distance = Inches(0.492)
    section.footer_distance = Inches(0.492)
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
    normal.font.size = Pt(11)
    normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(8)
    normal.paragraph_format.line_spacing = 1.333
    for name, size, before, after, color in [
        ("Heading 1", 16, 18, 10, "2E74B5"),
        ("Heading 2", 13, 12, 6, "2E74B5"),
    ]:
        style = doc.styles[name]
        style.font.name = "Calibri"
        style._element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
        style.font.size = Pt(size)
        style.font.color.rgb = RGBColor.from_string(color)
        style.paragraph_format.space_before = Pt(before)
        style.paragraph_format.space_after = Pt(after)
        style.paragraph_format.line_spacing = 1.333


def add_page_number(paragraph) -> None:
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = "PAGE"
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run._r.append(begin)
    run._r.append(instr)
    run._r.append(end)


def build_feature_docx(article: list[tuple[str, str]], path: Path, *, title: str, subtitle: str, source: str, host: str, guest: str) -> None:
    doc = Document()
    configure_feature_doc(doc)
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(3)
    set_run_font(p.add_run(title), size=24, bold=True, color="0B2545")
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(6)
    set_run_font(p.add_run(subtitle), size=13, color="555555")
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(12)
    set_run_font(p.add_run(source), size=9, color="555555")
    for kind, text in article:
        if kind == "section":
            doc.add_heading(text, level=1)
            continue
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(8)
        p.paragraph_format.line_spacing = 1.333
        if kind == "lead":
            p.paragraph_format.first_line_indent = Inches(0.25)
            set_run_font(p.add_run(text))
        elif kind == "q":
            set_run_font(p.add_run(f"{host}："), bold=True, color="1F4D78")
            set_run_font(p.add_run(text), bold=True)
        elif kind == "a":
            set_run_font(p.add_run(f"{guest}："), bold=True)
            set_run_font(p.add_run(text))
    add_page_number(doc.sections[0].footer.paragraphs[0])
    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(path)


def write_feature_markdown(article: list[tuple[str, str]], path: Path, *, title: str, subtitle: str, source: str, host: str, guest: str) -> None:
    lines = [f"# {title}", "", subtitle, "", source, ""]
    for kind, text in article:
        if kind == "section":
            lines.extend([f"## {text}", ""])
        elif kind == "lead":
            lines.extend([text, ""])
        elif kind == "q":
            lines.extend([f"{host}：{text}", ""])
        elif kind == "a":
            lines.extend([f"{guest}：{text}", ""])
    path.write_text("\n".join(lines), "utf-8")


def render_docx_if_requested(path: Path, output_dir: Path) -> None:
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        print("render skipped: LibreOffice/soffice not found", flush=True)
        return
    output_dir.mkdir(parents=True, exist_ok=True)
    cmd = [
        soffice,
        "--headless",
        "--convert-to",
        "pdf",
        "--outdir",
        str(output_dir),
        str(path),
    ]
    result = subprocess.run(cmd, text=True, capture_output=True)
    if result.returncode != 0:
        print(f"render skipped: LibreOffice failed for {path.name}: {result.stderr.strip()}", flush=True)
        return
    print(f"rendered PDF in {output_dir}", flush=True)


def audit_docx(path: Path) -> None:
    doc = Document(path)
    if not any(p.text.strip() for p in doc.paragraphs):
        raise RuntimeError(f"{path} has no text paragraphs")
    with zipfile.ZipFile(path) as zf:
        xml = zf.read("word/document.xml").decode("utf-8")
    if "w:pgSz" not in xml or "w:pgMar" not in xml:
        raise RuntimeError(f"{path} is missing page geometry")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Convert a Bilibili video into raw transcript, verbatim dialogue稿, and feature interview稿.",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter,
    )
    parser.add_argument("url", nargs="?", help="Bilibili URL, b23 short link, or BVID")
    parser.add_argument("--bvid", help="BVID if not supplied in URL")
    parser.add_argument("--cookies", type=Path, help="Optional Netscape cookies.txt for Bilibili")
    parser.add_argument("--output-dir", type=Path, default=DEFAULT_OUTPUT_DIR, help="Directory for final outputs")
    parser.add_argument("--work-dir", type=Path, help="Directory for intermediate files")
    parser.add_argument("--output-prefix", help="Output filename prefix; defaults to sanitized video title")
    parser.add_argument("--title", help="Override document title base")
    parser.add_argument("--host", default="主持人", help="Host/interviewer display name")
    parser.add_argument("--guest", default="嘉宾", help="Guest/interviewee display name")
    parser.add_argument("--speaker-mode", choices=["qa", "single", "unknown"], default="qa", help="Simple speaker labeling mode without diarization")
    parser.add_argument("--model", default="small", help="faster-whisper model name")
    parser.add_argument("--install-asr", action="store_true", help="Install faster-whisper into .tmp_asr_pkgs before ASR")
    parser.add_argument("--from-asr", type=Path, help="Use an existing asr_segments.json")
    parser.add_argument("--from-subtitle", type=Path, help="Use an existing subtitle json/srt/vtt file")
    parser.add_argument("--no-fetch", action="store_true", help="Skip Bilibili metadata/audio fetching")
    parser.add_argument("--fetch-only", action="store_true", help="Only fetch metadata and stop before subtitle/audio/ASR/document generation")
    parser.add_argument("--no-transcribe", action="store_true", help="Do not run ASR if subtitles/asr JSON are unavailable")
    parser.add_argument("--no-transcript-doc", action="store_true", help="Skip verbatim Markdown/DOCX generation")
    parser.add_argument("--no-feature-doc", action="store_true", help="Skip feature interview Markdown/DOCX generation")
    parser.add_argument("--feature-engine", choices=["offline", "llm"], default="offline", help="Feature interview generator")
    parser.add_argument("--feature-min", type=int, default=5000, help="Minimum feature interview character count target")
    parser.add_argument("--feature-max", type=int, default=8000, help="Maximum feature interview character count target")
    parser.add_argument("--openai-api-key", default=os.environ.get("OPENAI_API_KEY"), help="OpenAI-compatible API key for --feature-engine llm")
    parser.add_argument("--openai-base-url", default=os.environ.get("OPENAI_BASE_URL", DEFAULT_OPENAI_BASE_URL), help="OpenAI-compatible API base URL")
    parser.add_argument("--openai-model", default=os.environ.get("OPENAI_MODEL", DEFAULT_OPENAI_MODEL), help="OpenAI-compatible chat model")
    parser.add_argument("--llm-max-input-chars", type=int, default=48000, help="Maximum transcript characters sent to the LLM")
    parser.add_argument("--force-asr", action="store_true", help="Re-run ASR even if work-dir/asr_segments.json exists")
    parser.add_argument("--render", action="store_true", help="Try to convert DOCX outputs to PDF with LibreOffice/soffice")
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    if args.install_asr:
        print("installing ASR dependencies into workspace...", flush=True)
        install_asr_dependencies()

    cookies = load_cookies_header(args.cookies)
    url_or_bvid = args.bvid or args.url
    bvid, canonical_url = normalize_url(url_or_bvid, allow_resolve=not args.no_fetch) if url_or_bvid else (None, None)
    metadata: dict = {"bvid": bvid, "url": canonical_url or "", "title": args.title or "B站视频", "desc": "", "owner": ""}
    if not args.no_fetch:
        if not bvid:
            raise RuntimeError("BVID is required unless --no-fetch and --from-asr/--from-subtitle are supplied")
        metadata = fetch_metadata(bvid, cookies=cookies)
        print(f"title: {metadata.get('title')}", flush=True)
        print(f"duration: {metadata.get('duration')}s", flush=True)
        print(f"public subtitles: {len(subtitle_items(metadata))}", flush=True)
    if args.title:
        metadata["title"] = args.title

    prefix = sanitize_filename(args.output_prefix or metadata.get("title") or bvid or "bilibili_video")
    output_dir = args.output_dir
    work_dir = args.work_dir or default_work_dir(prefix)
    output_dir.mkdir(parents=True, exist_ok=True)
    work_dir.mkdir(parents=True, exist_ok=True)
    (work_dir / "video_metadata.json").write_text(json.dumps(metadata, ensure_ascii=False, indent=2), "utf-8")
    if args.fetch_only:
        print("fetch-only complete:", flush=True)
        print(f"- {work_dir / 'video_metadata.json'}", flush=True)
        return

    segments: list[Segment] = []
    source_kind = ""
    if args.from_subtitle:
        segments = load_subtitle_file(args.from_subtitle)
        source_kind = "local subtitle"
    elif args.from_asr:
        segments = load_segments_json(args.from_asr)
        source_kind = "existing ASR JSON"
    elif not args.no_fetch:
        segments = fetch_public_subtitle(metadata, work_dir, cookies=cookies)
        if segments:
            source_kind = "public subtitle"

    asr_json = work_dir / "asr_segments.json"
    raw_txt = output_dir / f"{prefix}_原始转写稿.txt"
    if not segments:
        if asr_json.exists() and not args.force_asr:
            segments = load_segments_json(asr_json)
            source_kind = "cached ASR JSON"
        elif args.no_transcribe:
            raise RuntimeError("No subtitles/ASR segments available, and --no-transcribe was supplied")
        else:
            audio_url = (metadata.get("audio") or {}).get("base_url")
            if not audio_url:
                raise RuntimeError("No public audio stream found; provide --from-asr or --from-subtitle")
            audio_path = work_dir / "audio.m4a"
            if not audio_path.exists() or audio_path.stat().st_size < 1024 * 1024:
                print("downloading audio...", flush=True)
                download_file(audio_url, audio_path, referer=metadata.get("url") or "", cookies=cookies)
            duration = float(metadata.get("duration") or 0)
            if duration:
                lo = duration / 60 * 0.30
                hi = duration / 60 * 0.60
                print(f"ASR may take about {lo:.0f}-{hi:.0f} minutes on CPU for this video.", flush=True)
            segments = transcribe_audio(audio_path, args.model, asr_json, raw_txt)
            source_kind = "new ASR"
    if source_kind != "new ASR":
        write_segments_json(segments, asr_json, info={"source": source_kind})
        write_raw_transcript(segments, raw_txt)
    print(f"segments: {len(segments)} ({source_kind})", flush=True)

    turns = segments_to_turns(segments, host=args.host, guest=args.guest, speaker_mode=args.speaker_mode)
    print(f"turns: {len(turns)}", flush=True)

    output_title = args.title or metadata.get("title") or prefix
    produced: list[Path] = [raw_txt, asr_json, work_dir / "video_metadata.json"]
    if not args.no_transcript_doc:
        transcript_md = output_dir / f"{prefix}_逐字对话稿.md"
        transcript_docx = output_dir / f"{prefix}_逐字对话稿.docx"
        md = build_transcript_markdown(metadata, turns, host=args.host, guest=args.guest, output_title=output_title)
        transcript_md.write_text(md, "utf-8")
        markdown_to_docx(md, transcript_docx)
        audit_docx(transcript_docx)
        produced.extend([transcript_md, transcript_docx])
        if args.render:
            render_docx_if_requested(transcript_docx, output_dir / f"{prefix}_逐字对话稿_render")

    if not args.no_feature_doc:
        feature_md = output_dir / f"{prefix}_专题访谈稿.md"
        feature_docx = output_dir / f"{prefix}_专题访谈稿.docx"
        if args.feature_engine == "llm":
            article = build_feature_article_with_llm(
                metadata,
                turns,
                host=args.host,
                guest=args.guest,
                min_chars=args.feature_min,
                max_chars=args.feature_max,
                api_key=args.openai_api_key,
                base_url=args.openai_base_url,
                model=args.openai_model,
                max_input_chars=args.llm_max_input_chars,
            )
        else:
            article = build_feature_article(metadata, turns, host=args.host, guest=args.guest, min_chars=args.feature_min, max_chars=args.feature_max)
        article_chars = sum(len(text) for _, text in article)
        feature_title = f"{output_title}：专题访谈稿"
        subtitle = f"根据视频逐字稿整理，保留 {args.host} 与 {args.guest} 的问答结构"
        source = f"来源：{metadata.get('url') or ''}"
        write_feature_markdown(article, feature_md, title=feature_title, subtitle=subtitle, source=source, host=args.host, guest=args.guest)
        build_feature_docx(article, feature_docx, title=feature_title, subtitle=subtitle, source=source, host=args.host, guest=args.guest)
        audit_docx(feature_docx)
        produced.extend([feature_md, feature_docx])
        print(f"feature engine: {args.feature_engine}", flush=True)
        print(f"feature chars: {article_chars}", flush=True)
        if args.render:
            render_docx_if_requested(feature_docx, output_dir / f"{prefix}_专题访谈稿_render")

    print("produced:", flush=True)
    for path in produced:
        print(f"- {path}", flush=True)


if __name__ == "__main__":
    main()
