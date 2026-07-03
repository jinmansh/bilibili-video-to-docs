# bilibili-video-to-docs

把 B站公开视频转换成可编辑文档：原始转写稿、逐字对话稿和专题访谈稿。

这是一个 Windows PowerShell 优先的 Python CLI 项目。它优先使用 B站公开字幕；如果公开视频没有字幕，可以下载公开视频音频并用本地 `faster-whisper` 做 ASR。专题访谈稿默认使用离线规则整理，也可以显式开启 OpenAI-compatible LLM 接口。

## 功能范围

- 支持 B站链接、短链或 BV 号。
- 支持本地字幕文件：`.json`、`.srt`、`.vtt`。
- 支持复用已有 `asr_segments.json`，跳过联网和转写。
- 输出 `.docx`、`.md`、`.txt` 和中间 JSON。
- 说话人标注为简单规则模式，不做自动声纹分离。
- 第一版不支持本地音视频文件和其他视频平台。

## 安装

在项目目录执行：

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

如果需要在无字幕视频上运行本地 ASR，再安装可选依赖：

```powershell
pip install -r requirements-asr.txt
```

也可以让脚本安装 ASR 依赖到项目内 `.tmp_asr_pkgs/`：

```powershell
python .\bilibili_video_to_docs.py "B站链接" --install-asr --fetch-only
```

## 快速开始

先预检链接、标题、时长和字幕状态：

```powershell
python .\bilibili_video_to_docs.py "B站链接" --output-prefix "视频短标题" --fetch-only
```

生成完整文档：

```powershell
python .\bilibili_video_to_docs.py "B站链接" --host "主持人名" --guest "嘉宾名" --output-prefix "视频短标题"
```

默认最终文件写入：

```text
outputs/
```

默认中间文件写入：

```text
work/<视频短标题>/
```

## 产出文件

最终文档：

- `outputs/<prefix>_逐字对话稿.docx`
- `outputs/<prefix>_逐字对话稿.md`
- `outputs/<prefix>_专题访谈稿.docx`
- `outputs/<prefix>_专题访谈稿.md`
- `outputs/<prefix>_原始转写稿.txt`

中间产物：

- `work/<prefix>/video_metadata.json`
- `work/<prefix>/audio.m4a`
- `work/<prefix>/asr_segments.json`

## 复用已有文件

从已有 ASR JSON 生成文档：

```powershell
python .\bilibili_video_to_docs.py --no-fetch --from-asr ".\work\demo\asr_segments.json" --host "主持人名" --guest "嘉宾名" --output-prefix "demo"
```

从本地字幕生成文档：

```powershell
python .\bilibili_video_to_docs.py --no-fetch --from-subtitle ".\subtitle.srt" --host "主持人名" --guest "嘉宾名" --output-prefix "demo"
```

## 专题稿生成模式

默认离线规则版：

```powershell
python .\bilibili_video_to_docs.py "B站链接" --feature-engine offline
```

显式开启 OpenAI-compatible LLM：

```powershell
$env:OPENAI_API_KEY="你的 API key"
$env:OPENAI_BASE_URL="https://api.openai.com/v1"
$env:OPENAI_MODEL="gpt-4o-mini"
python .\bilibili_video_to_docs.py "B站链接" --host "主持人名" --guest "嘉宾名" --output-prefix "demo" --feature-engine llm
```

注意：`--feature-engine llm` 会把转写文本发送到你配置的第三方 API。不开启该参数时，专题稿生成不调用 LLM。

## 常用参数

- `--fetch-only`：只预检视频信息和字幕状态。
- `--install-asr`：安装 ASR 依赖到 `.tmp_asr_pkgs/`。
- `--from-asr`：从已有 `asr_segments.json` 生成文档。
- `--from-subtitle`：从本地字幕生成文档。
- `--no-feature-doc`：不生成专题访谈稿。
- `--no-transcript-doc`：不生成逐字对话稿。
- `--speaker-mode qa|single|unknown`：简单说话人标注模式。
- `--cookies`：传入 Netscape 格式 B站 cookies.txt，用于访问需要登录态的视频。
- `--render`：如果本机有 LibreOffice/soffice，尝试把 DOCX 转为 PDF 进行人工检查。

## 测试

```powershell
python -m py_compile .\bilibili_video_to_docs.py
python -m unittest discover -s tests
```

网络相关的 B站 `--fetch-only` 建议作为手工验收执行，不放入默认测试。


