# cutcli

一个可在代理环境（Codex / OpenClaw / ClaudeCode）里调用的 CLI：
- `render`：将 `pptx/ppt/pdf` 转为教学视频（逐页配音）
- `edit`：基础视频编辑（裁切、裁剪、缩放、重采样）
- `doctor`：检测环境依赖并输出修复建议
- `install`：输出安装命令，支持可选自动安装 pyttsx3

## 安装

```bash
python3 -m pip install -e /Users/chenxiyu/Git/CutCLI
```

或直接调用模块：

```bash
python3 -m cutcli render input.pptx out.mp4
```

依赖策略：
- 音视频主流程通过 Python 包 `imageio-ffmpeg` 提供 ffmpeg 能力，通常不需要用户手动 `brew install ffmpeg`。
- PDF 拆页通过 Python 包 `pypdfium2` 完成，通常不需要用户安装 `pdftoppm`。
- `PowerPoint` 只在处理 `.ppt/.pptx` 时需要。
- `.pdf` 输入不需要 PowerPoint。

转换约束说明：
- 本工具 `PPT/PPTX` 转换依赖 PowerPoint，不支持不安装 PowerPoint 的环境直接转换 `.ppt/.pptx`。
- 未检测到 PowerPoint 的场景，请先使用 `.pdf` 输入继续生成。

可选朗读后端（按需安装）：
- `pyttsx3`
- `espeak-ng` / `espeak`
- macOS 可用系统 `say`

## 给小白的安装体验

小白建议按顺序执行：

```bash
cutcli doctor
cutcli install
```

`doctor` 会告诉你：
- Python 侧 ffmpeg/PDF 渲染能力是否就绪
- 当前系统下推荐的一键安装命令
- 可选朗读组件状态
- 是否检测到 PowerPoint

`install` 负责可自动化的部分（Python 包），并继续输出系统依赖建议：

```bash
cutcli install --auto-pyttsx3
cutcli install --force-pyttsx3
```

## render 新特性

支持的核心能力：

### 1) 自动字幕

支持三种字幕模式：
- `--subtitles none`：无字幕（默认）
- `--subtitles srt`：生成同名 `*.srt`
- `--subtitles hard`：硬字幕（画面内字幕）
- `--subtitles both`：同时生成硬字幕 + SRT

### 2) 多说话人分段配音

配音有两层控制：
- `--speaker-mode`
  - `single`：单一说话人（默认）
  - `page`：每页切换说话人（按 `--speakers` 轮换）
  - `segment`：按段切换说话人（按 `--speaker-segment-mode` 切片后轮换）
- `--speakers`：逗号分隔的讲述人列表，如 `"Alice,Bob,Charlie"`
- `--speaker-segment-mode`
  - `page`：按页作为一个文本块
  - `segment`：按标点拆分文本（。，！？;；,）

### 3) 自动转场

通过 `--fade-seconds` 为每个片段加淡入淡出转场。

### 4) 背景音乐混音

- `--bgm`：背景音乐文件路径（mp3/wav）
- `--bgm-volume`：音量倍数（默认 `0.18`）

### 5) 自动生成建议的前后端安装流程

```bash
cutcli render lecture.pptx lesson.mp4 --tts --subtitles both --bgm music.mp3
```

```bash
cutcli install --auto-pyttsx3
```

## 使用示例

1. 将 ppt 转成 4 秒每页、带朗读视频
```bash
cutcli render lecture.pptx lecture.mp4 --tts --seconds-per-slide 5 --size 1920x1080
```

2. 只生成前 10 页
```bash
cutcli render lecture.pptx lecture.mp4 --pages 1 10 --tts
```

3. 仅生成字幕（硬字幕）
```bash
cutcli render lecture.pptx lecture.mp4 --subtitles hard
```

4. 多说话人按页轮换 + 标点分段 + 双字幕
```bash
cutcli render lecture.pptx lecture.mp4 \
  --tts --speaker-mode segment --speakers "Alice,Bob,Charlie" \
  --speaker-segment-mode segment --subtitles both --bgm music.mp3
```

5. 对已经生成的视频做剪辑
```bash
cutcli edit lecture.mp4 lecture_short.mp4 --start 00:00:10 --end 00:02:00 --scale 1280x720
```
