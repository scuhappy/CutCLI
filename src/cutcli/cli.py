from __future__ import annotations

import argparse
import importlib.util
import re
import shutil
import subprocess
import tempfile
import zipfile
import platform
import sys
import wave
from pathlib import Path
from typing import List, Optional, Tuple
from xml.etree import ElementTree as ET


def run(cmd, **kwargs):
    return subprocess.run(cmd, check=True, **kwargs)


def has_cmd(name: str) -> bool:
    return shutil.which(name) is not None


def has_python_module(name: str) -> bool:
    return importlib.util.find_spec(name) is not None


def ffmpeg_exe() -> str:
    if has_cmd("ffmpeg"):
        return shutil.which("ffmpeg") or "ffmpeg"
    try:
        import imageio_ffmpeg

        return imageio_ffmpeg.get_ffmpeg_exe()
    except Exception as exc:
        raise RuntimeError("缺少 ffmpeg 能力：请重新安装 cutcli 以安装 imageio-ffmpeg。") from exc


def ffprobe_exe() -> Optional[str]:
    if has_cmd("ffprobe"):
        return shutil.which("ffprobe") or "ffprobe"
    return None


def has_ffmpeg() -> bool:
    try:
        return Path(ffmpeg_exe()).exists() or has_cmd("ffmpeg")
    except Exception:
        return False


def require_cmd(name: str):
    if not has_cmd(name):
        raise RuntimeError(f"缺少依赖命令: {name}")


def has_powerpoint() -> bool:
    system = detect_platform()
    if system == "windows":
        if not has_cmd("powershell"):
            return False
        script = "try { $app = New-Object -ComObject PowerPoint.Application; $app.Quit(); exit 0 } catch { exit 1 }"
        result = subprocess.run(
            ["powershell", "-NoProfile", "-Command", script],
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )
        return result.returncode == 0
    if system == "macos":
        return Path("/Applications/Microsoft PowerPoint.app").exists()
    return False


def detect_platform() -> str:
    s = platform.system().lower()
    if s == "darwin":
        return "macos"
    if s == "linux":
        return "linux"
    if s == "windows":
        return "windows"
    return s


def recommend_install_cmd(platform_key: str, target: str) -> Optional[str]:
    table = {
        "ffmpeg": {
            "macos": "brew install ffmpeg",
            "linux": "sudo apt update && sudo apt install -y ffmpeg",
            "windows": "winget install --id Gyan.FFmpeg",
        },
        "espeak": {
            "macos": "brew install espeak",
            "linux": "sudo apt update && sudo apt install -y espeak-ng",
            "windows": "winget install --id espeak.ESpeak",
        },
    }
    return table.get(target, {}).get(platform_key)


def normalize_command_status(name: str, missing_ok: bool = True) -> str:
    if has_cmd(name):
        return "已安装"
    return "未安装" if missing_ok else "未安装(必须)"


def install_python_package(pkg: str):
    exe = Path(sys.executable)
    cmd = [str(exe), "-m", "pip", "install", pkg]
    run(cmd)


def run_doctor() -> str:
    p = detect_platform()
    has_pp = has_powerpoint()
    items = [
        ("espeak-ng", True, "朗读后备1"),
        ("espeak", True, "朗读后备2"),
    ]

    ffmpeg_path = None
    try:
        ffmpeg_path = ffmpeg_exe()
    except Exception:
        pass

    lines = [
        "cutcli 环境检查（doctor）",
        f"平台: {p}",
        "",
        "核心能力：",
        f"- ffmpeg    {'已就绪' if ffmpeg_path else '未就绪'}  (系统 ffmpeg 或 imageio-ffmpeg)",
        f"- pdfium    {'已就绪' if has_python_module('pypdfium2') else '未就绪'}  (Python PDF 渲染)",
        "",
        "可选系统命令：",
    ]

    for name, _optional, desc in items:
        lines.append(f"- {name:10} {normalize_command_status(name)}  ({desc})")
        cmd = recommend_install_cmd(p, name if name != "pdftoppm" else None)
        if cmd and not has_cmd(name):
            lines.append(f"  修复: {cmd}")
    lines.append(f"- {'PowerPoint':10} {'已安装' if has_pp else '未安装'}  (PPT/PPTX 转 PDF 优先路径)")

    try:
        import pyttsx3  # noqa: F401

        lines.append("- pyttsx3   已安装  (Python 朗读后端)")
    except Exception:
        lines.append("- pyttsx3   未安装  (可选，建议用于中文场景)")
        lines.append("  修复: python3 -m pip install pyttsx3")

    if p == "macos":
        if not has_cmd("say"):
            lines.append("- say       未安装（系统 TTS 可用，通常随 macOS 自带）")
        else:
            lines.append("- say       已安装（macOS 系统 TTS）")
    return "\n".join(lines)


def run_install(auto_pyttsx3: bool = False, force_pyttsx3: bool = False):
    p = detect_platform()
    has_pp = has_powerpoint()
    lines = [
        "cutcli install 提示：",
        "主流程尽量依赖 Python 包。系统命令只作为可选增强或平台能力。"
    ]

    missing = []
    if not has_cmd("espeak-ng") and not has_cmd("espeak"):
        missing.append("espeak")

    if missing:
        lines.append("")
        lines.append("未检测到：")
        for item in sorted(set(missing)):
            cmd = recommend_install_cmd(p, item if item != "ffmpeg" else "ffmpeg")
            if item == "soffice":
                lines.append(f"- {item}: {recommend_install_cmd(p, 'soffice')}")
            elif item == "espeak":
                lines.append(f"- {item}: {recommend_install_cmd(p, 'espeak')}")
            else:
                lines.append(f"- {item}: {recommend_install_cmd(p, item)}")
    else:
        lines.append("")
        lines.append("核心命令已就绪。")

    lines.append("")

    if auto_pyttsx3 or force_pyttsx3:
        try:
            import pyttsx3  # noqa: F401
            lines.append("pyttsx3 已存在，无需安装。")
        except Exception:
            lines.append("正在安装 pyttsx3...")
            install_python_package("pyttsx3")
            lines.append("pyttsx3 安装完成。")

    lines.append("可复制执行：")
    lines.append(f"- 平台: {p}")
    lines.append("- ffmpeg: 已由 Python 包 imageio-ffmpeg 提供；系统 ffmpeg 可选")
    lines.append(f"- espeak-ng/espeak: {recommend_install_cmd(p, 'espeak')}")
    return "\n".join(lines)


def split_name_num(name: str):
    m = re.findall(r"\d+", name)
    if not m:
        return []
    return list(map(int, m))


def natural_sort(paths: List[Path]) -> List[Path]:
    return sorted(paths, key=lambda p: split_name_num(p.name))


def read_text_from_file(file_path: Path) -> List[str]:
    if not file_path.exists():
        return []
    try:
        text = file_path.read_bytes().decode("utf-8", errors="ignore")
    except OSError:
        return []
    try:
        root = ET.fromstring(text)
    except ET.ParseError:
        return []
    out = []
    for node in root.iter():
        if node.tag.endswith("}t") and node.text:
            v = node.text.strip()
            if v:
                out.append(v)
    return out


def read_text_from_file_from_zip(z: zipfile.ZipFile, member: Path) -> List[str]:
    if str(member) not in z.namelist():
        return []
    try:
        data = z.read(str(member)).decode("utf-8", errors="ignore")
        root = ET.fromstring(data)
    except Exception:
        return []
    out = []
    for node in root.iter():
        if node.tag.endswith("}t") and node.text:
            v = node.text.strip()
            if v:
                out.append(v)
    return out


def parse_pptx_texts(pptx_path: Path) -> List[str]:
    with zipfile.ZipFile(pptx_path) as z:
        slide_files = sorted(
            [n for n in z.namelist() if n.startswith("ppt/slides/slide") and n.endswith(".xml")]
        )
        results: List[str] = []
        for name in slide_files:
            slide_xml = Path(f"{name}")
            texts = read_text_from_file_from_zip(z, slide_xml)
            notes_name = _notes_name(name)
            texts.extend(read_text_from_file_from_zip(z, Path(notes_name)))
            content = " ".join(texts).strip()
            results.append(content)
    return results


def convert_with_powerpoint(pptx: Path, out_dir: Path) -> Optional[Path]:
    if detect_platform() != "windows":
        return None
    if not has_cmd("powershell"):
        return None

    out_dir.mkdir(parents=True, exist_ok=True)
    pdf_path = out_dir / f"{pptx.stem}.pdf"
    ppt_path_esc = str(pptx).replace("'", "''")
    pdf_path_esc = str(pdf_path).replace("'", "''")

    script = (
        "Set-StrictMode -Version Latest\n"
        "$ErrorActionPreference = 'Stop'\n"
        "$app = New-Object -ComObject PowerPoint.Application\n"
        "$pres = $null\n"
        "try {\n"
        f"    $pres = $app.Presentations.Open('{ppt_path_esc}', 0, 0, 0)\n"
        f"    $pres.SaveAs('{pdf_path_esc}', 32)\n"
        "    $pres.Close()\n"
        "    $app.Quit()\n"
        "} finally {\n"
        "    if ($pres) { $pres.Close() | Out-Null }\n"
        "    if ($app) { $app.Quit() | Out-Null }\n"
        "}\n"
    )

    run(["powershell", "-NoProfile", "-Command", script])
    if pdf_path.exists():
        return pdf_path
    return None


def _notes_name(slide_xml_name: str) -> str:
    name = Path(slide_xml_name).name
    num = re.findall(r"\d+", name)
    idx = num[0] if num else "1"
    return f"ppt/notesSlides/notesSlide{idx}.xml"


def convert_pptx_to_pdf(pptx: Path, out_dir: Path) -> Path:
    if not has_powerpoint():
        raise RuntimeError(
            "当前功能依赖 PowerPoint。未检测到 PowerPoint 时，不支持 .ppt/.pptx 直接转换。"
            "请使用已导出的 PDF 文件运行 cutcli。"
        )

    converted = convert_with_powerpoint(pptx, out_dir)
    if converted:
        return converted

    raise RuntimeError("PowerPoint 已检测到但转换失败。请关闭所有 PowerPoint 实例后重试。")


def detect_media_duration(media_path: Path) -> float:
    if not media_path.exists() or media_path.stat().st_size == 0:
        return 0.0
    if media_path.suffix.lower() == ".wav":
        try:
            with wave.open(str(media_path), "rb") as wav:
                frames = wav.getnframes()
                rate = wav.getframerate()
                if rate:
                    return frames / float(rate)
        except Exception:
            pass
    probe = ffprobe_exe()
    if not probe:
        return 0.0
    cmd = [
        probe,
        "-v",
        "error",
        "-show_entries",
        "format=duration",
        "-of",
        "default=nk=1:nw=1",
        str(media_path),
    ]
    p = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True)
    if p.returncode != 0:
        return 0.0
    try:
        return float((p.stdout or "").strip().splitlines()[0])
    except (ValueError, IndexError):
        return 0.0


def synthesize_text_to_audio(
    text: str,
    out_file: Path,
    engine: str,
    voice: Optional[str],
    rate: int,
) -> Optional[Path]:
    text = (text or "").strip()
    if not text:
        return None
    out_file.parent.mkdir(parents=True, exist_ok=True)

    if engine in {"auto", "pyttsx3"}:
        try:
            import pyttsx3

            eng = pyttsx3.init()
            if voice:
                for v in eng.getProperty("voices"):
                    if voice.lower() in v.id.lower() or voice.lower() in getattr(v, "name", "").lower():
                        eng.setProperty("voice", v.id)
                        break
            eng.setProperty("rate", rate)
            eng.save_to_file(text, str(out_file))
            eng.runAndWait()
            if out_file.exists():
                return out_file
        except Exception:
            if engine == "pyttsx3":
                raise RuntimeError("pyttsx3 已配置为强制后端，但未成功生成音频。")

    if engine in {"auto", "say"} and has_cmd("say"):
        cmd = [
            "say",
            "-r",
            str(rate),
            "-o",
            str(out_file),
            text,
        ]
        if voice:
            cmd.insert(1, "-v")
            cmd.insert(2, voice)
        run(cmd)
        return out_file

    for cmd_name in ("espeak-ng", "espeak"):
        if engine in {"auto", cmd_name} and has_cmd(cmd_name):
            cmd = [
                cmd_name,
                "-w",
                str(out_file),
                "-s",
                str(rate),
                text,
            ]
            if voice:
                cmd.insert(1, f"-{voice}")
            run(cmd)
            return out_file

    if engine != "auto":
        raise RuntimeError(f"未能使用后端 {engine} 进行朗读，请安装可用 TTS 工具")

    return None


def split_into_segments(text: str, mode: str) -> List[str]:
    text = (text or "").strip()
    if not text:
        return []
    if mode == "segment":
        parts = [p.strip() for p in re.split(r"[。！？!?；;，,\n]+", text) if p.strip()]
        return parts if parts else [text]
    return [text]


def parse_speaker_list(raw: Optional[str]) -> List[str]:
    if not raw:
        return []
    voices = [v.strip() for v in raw.split(",") if v.strip()]
    return voices


def choose_voice(index: int, mode: str, default_voice: Optional[str], voices: List[str]) -> Optional[str]:
    if mode == "single":
        return default_voice
    if voices:
        return voices[(index - 1) % len(voices)]
    return default_voice


def srt_timestamp(seconds: float) -> str:
    total_ms = max(0, int(round(seconds * 1000)))
    ms = total_ms % 1000
    total_sec = total_ms // 1000
    s = total_sec % 60
    m = (total_sec // 60) % 60
    h = total_sec // 3600
    return f"{h:02d}:{m:02d}:{s:02d},{ms:03d}"


def write_srt(chunks: List[Tuple[float, float, str]], output: Path):
    lines = []
    for idx, (start, end, text) in enumerate(chunks, 1):
        lines.append(str(idx))
        lines.append(f"{srt_timestamp(start)} --> {srt_timestamp(end)}")
        lines.append(text.strip())
        lines.append("")
    output.write_text("\n".join(lines), encoding="utf-8")


def escape_drawtext_text(text: str) -> str:
    return text.replace("\\", "\\\\").replace(":", "\\:").replace("'", "\\'").replace("\n", "\\n")


def render_slide_video(
    image: Path,
    audio: Optional[Path],
    out_file: Path,
    duration: float,
    fps: int,
    size: str,
    pause: float,
    subtitle_text: Optional[str],
    transition: float = 0.35,
) -> float:
    ffmpeg = ffmpeg_exe()
    width, height = size.lower().split("x")
    effective = max(duration, pause)
    if audio and audio.exists() and audio.stat().st_size > 0:
        a_dur = detect_media_duration(audio)
        final_dur = max(effective, a_dur + pause)
    else:
        final_dur = effective

    fade = min(transition, final_dur / 3.0)
    vf = [f"scale={width}:{height}:force_original_aspect_ratio=increase", f"crop={width}:{height}"]

    if fade > 0:
        vf.append(f"fade=t=in:st=0:d={fade:.3f}")
        vf.append(f"fade=t=out:st={max(final_dur - fade, 0):.3f}:d={fade:.3f}")

    if subtitle_text:
        subtitle = escape_drawtext_text(subtitle_text)
        vf.append("drawtext=" + ",".join([
            "text='" + subtitle + "'",
            "fontsize=36",
            "fontcolor=white",
            "box=1",
            "boxcolor=black@0.45",
            "boxborderw=8",
            "x=(w-text_w)/2",
            "y=h-th-120",
        ]))

    vf_expr = ",".join(vf)

    if audio and audio.exists() and audio.stat().st_size > 0:
        pad = max(0.0, final_dur - a_dur)
        cmd = [
            ffmpeg,
            "-y",
            "-loop",
            "1",
            "-i",
            str(image),
            "-i",
            str(audio),
            "-filter_complex",
            f"[1:a]apad=pad_dur={pad:.3f}[a]",
            "-map",
            "0:v",
            "-map",
            "[a]",
            "-t",
            f"{final_dur:.3f}",
            "-vf",
            vf_expr,
            "-r",
            str(fps),
            "-c:v",
            "libx264",
            "-pix_fmt",
            "yuv420p",
            "-c:a",
            "aac",
            "-b:a",
            "160k",
            str(out_file),
        ]
    else:
        cmd = [
            ffmpeg,
            "-y",
            "-loop",
            "1",
            "-i",
            str(image),
            "-f",
            "lavfi",
            "-i",
            "anullsrc=r=48000:cl=stereo",
            "-t",
            f"{final_dur:.3f}",
            "-map",
            "0:v",
            "-map",
            "1:a",
            "-vf",
            vf_expr,
            "-r",
            str(fps),
            "-c:v",
            "libx264",
            "-pix_fmt",
            "yuv420p",
            "-c:a",
            "aac",
            "-b:a",
            "160k",
            str(out_file),
        ]

    run(cmd)
    return final_dur


def pdf_to_images(pdf: Path, out_dir: Path, dpi: int, size: str) -> List[Path]:
    out_dir.mkdir(parents=True, exist_ok=True)
    images: List[Path] = []

    try:
        import pypdfium2 as pdfium

        doc = pdfium.PdfDocument(str(pdf))
        scale = dpi / 72.0
        for idx, page in enumerate(doc, 1):
            image = page.render(scale=scale).to_pil()
            out_file = out_dir / f"slide-{idx:03d}.png"
            image.save(out_file)
            images.append(out_file)
        doc.close()
    except Exception:
        images = []

    if not images:
        ffmpeg = ffmpeg_exe()
        cmd = [
            ffmpeg,
            "-y",
            "-i",
            str(pdf),
            "-vf",
            f"scale={size}:force_original_aspect_ratio=increase,crop={size}",
            str(out_dir / "slide-%03d.png"),
        ]
        run(cmd)
        images = natural_sort(list(out_dir.glob("slide-*.png")))

    if not images:
        raise RuntimeError("未能导出幻灯片图片，请重新安装 cutcli 以安装 pypdfium2。")
    return images


def concat_segments(segments: List[Path], output: Path):
    ffmpeg = ffmpeg_exe()
    with tempfile.NamedTemporaryFile("w", suffix=".txt", delete=False) as f:
        for p in segments:
            f.write(f"file '{p}'\n")
        list_file = Path(f.name)
    cmd = [
        ffmpeg,
        "-y",
        "-f",
        "concat",
        "-safe",
        "0",
        "-i",
        str(list_file),
        "-c:v",
        "libx264",
        "-c:a",
        "aac",
        "-pix_fmt",
        "yuv420p",
        str(output),
    ]
    try:
        run(cmd)
    finally:
        list_file.unlink(missing_ok=True)


def doctor_command(_args):
    print(run_doctor())
    return 0


def install_command(args):
    print(run_install(auto_pyttsx3=args.auto_pyttsx3, force_pyttsx3=args.force_pyttsx3))
    return 0


def mix_background_music(input_video: Path, music: Path, volume: float, output: Path):
    ffmpeg = ffmpeg_exe()
    if not music.exists():
        raise FileNotFoundError(f"背景音乐不存在: {music}")

    cmd = [
        ffmpeg,
        "-y",
        "-stream_loop",
        "-1",
        "-i",
        str(music),
        "-i",
        str(input_video),
        "-filter_complex",
        f"[0:a]volume={volume},aformat=sample_fmts=fltp:sample_rates=48000:channel_layouts=stereo[bgm];"
        "[1:a]aformat=sample_fmts=fltp:sample_rates=48000:channel_layouts=stereo[narration];"
        "[bgm][narration]amix=inputs=2:duration=first:dropout_transition=0[aout]",
        "-map",
        "1:v",
        "-map",
        "[aout]",
        "-c:v",
        "copy",
        "-c:a",
        "aac",
        "-shortest",
        str(output),
    ]
    run(cmd)


def render_command(args):
    ffmpeg_exe()
    source = Path(args.input).expanduser().resolve()
    if not source.exists():
        raise FileNotFoundError(f"输入文件不存在: {source}")

    out = Path(args.output).expanduser().resolve()
    out.parent.mkdir(parents=True, exist_ok=True)

    with tempfile.TemporaryDirectory(prefix="cutcli-") as workdir:
        work = Path(workdir)
        if source.suffix.lower() in {".ppt", ".pptx"}:
            pdf_path = convert_pptx_to_pdf(source, work)
            slide_texts = parse_pptx_texts(source)
        else:
            if source.suffix.lower() != ".pdf":
                raise RuntimeError("仅支持 .ppt/.pptx/.pdf")
            pdf_path = source
            slide_texts = []

        images = pdf_to_images(pdf_path, work / "frames", args.dpi, args.size)

        if not images:
            raise RuntimeError("未发现可用幻灯片图片")

        if args.pages:
            start, end = args.pages
            images = images[start - 1 : end]
            slide_texts = slide_texts[start - 1 : end]

        seg_dir = work / "segments"
        seg_dir.mkdir(parents=True)
        segments: List[Path] = []
        subtitles: List[Tuple[float, float, str]] = []

        global_segment_idx = 0
        current_time = 0.0
        speaker_voices = parse_speaker_list(args.speakers)

        for slide_no, image in enumerate(images, 1):
            raw_text = slide_texts[slide_no - 1] if slide_no - 1 < len(slide_texts) else ""
            text_chunks = split_into_segments(raw_text, args.speaker_segment_mode)

            if not text_chunks:
                text_chunks = [""]

            for text_no, text in enumerate(text_chunks, 1):
                global_segment_idx += 1
                segment_text = text.strip()
                voice_for_this_segment = choose_voice(
                    global_segment_idx if args.speaker_mode == "segment" else slide_no,
                    args.speaker_mode,
                    args.voice,
                    speaker_voices,
                )

                audio_file = None
                if args.tts and segment_text:
                    audio_file = seg_dir / f"voice-{global_segment_idx:04d}.wav"
                    audio_file = synthesize_text_to_audio(
                        text=segment_text,
                        out_file=audio_file,
                        engine=args.tts_engine,
                        voice=voice_for_this_segment,
                        rate=args.tts_rate,
                    )

                seg_file = seg_dir / f"seg-{global_segment_idx:04d}.mp4"
                seg_dur = render_slide_video(
                    image=image,
                    audio=audio_file,
                    out_file=seg_file,
                    duration=args.seconds_per_slide,
                    fps=args.fps,
                    size=args.size,
                    pause=args.pause,
                    subtitle_text=segment_text if args.subtitles in {"hard", "both", "srt"} else "",
                    transition=args.fade_seconds,
                )
                segments.append(seg_file)

                if args.subtitles in {"srt", "both"}:
                    subtitle_content = segment_text or ("[无语音]" if not segment_text else segment_text)
                    if args.tts and subtitle_content:
                        end_time = current_time + seg_dur
                        subtitles.append((current_time, end_time, subtitle_content))
                        current_time = end_time
                    elif subtitle_content and not args.tts:
                        end_time = current_time + seg_dur
                        subtitles.append((current_time, end_time, subtitle_content))
                        current_time = end_time
                    else:
                        current_time += seg_dur
                else:
                    current_time += seg_dur

        concat_segments(segments, out)

        if args.subtitles in {"srt", "both"}:
            srt_path = out.with_suffix(".srt")
            write_srt(subtitles, srt_path)

        if args.bgm:
            mixed_path = out.with_name(out.stem + "-with-bgm" + out.suffix)
            mix_background_music(out, Path(args.bgm).expanduser().resolve(), args.bgm_volume, mixed_path)
            # 覆盖最终输出
            out.unlink(missing_ok=True)
            mixed_path.replace(out)

    return 0


def edit_command(args):
    ffmpeg = ffmpeg_exe()
    input_file = Path(args.input).resolve()
    output = Path(args.output).resolve()
    if not input_file.exists():
        raise FileNotFoundError(f"输入视频不存在: {input_file}")

    cmd = [ffmpeg, "-y", "-i", str(input_file)]

    vf = []
    if args.start:
        cmd.extend(["-ss", args.start])
    if args.end:
        cmd.extend(["-to", args.end])
    if args.crop:
        vf.append(f"crop={args.crop}")
    if args.scale:
        vf.append(f"scale={args.scale}")
    if vf:
        cmd.extend(["-vf", ",".join(vf)])
    if args.fps:
        cmd.extend(["-r", str(args.fps)])

    cmd.extend(["-c:v", "libx264", "-c:a", "aac", str(output)])
    run(cmd)
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="cutcli: PPT/视频命令行工具")
    sub = parser.add_subparsers(dest="action", required=True)

    doctor = sub.add_parser("doctor", help="检查环境依赖，输出安装建议")
    doctor.set_defaults(func=doctor_command)

    install = sub.add_parser("install", help="输出依赖安装建议/可选自动安装 pyttsx3")
    install.add_argument("--auto-pyttsx3", action="store_true", help="尝试自动安装 pyttsx3")
    install.add_argument("--force-pyttsx3", action="store_true", help="强制安装/重装 pyttsx3")
    install.set_defaults(func=install_command)

    p = sub.add_parser("render", help="将 PPT 转为教学视频（带朗读）")
    p.add_argument("input", help="输入 ppt/pptx/pdf 文件")
    p.add_argument("output", help="输出 mp4")
    p.add_argument("--seconds-per-slide", type=float, default=4.0)
    p.add_argument("--pause", type=float, default=0.5)
    p.add_argument("--fade-seconds", type=float, default=0.35)
    p.add_argument("--dpi", type=int, default=150)
    p.add_argument("--size", default="1280x720")
    p.add_argument("--fps", type=int, default=30)
    p.add_argument("--pages", nargs=2, type=int, metavar=("START", "END"))

    p.add_argument("--tts", action="store_true", help="开启文本朗读")
    p.add_argument("--tts-engine", default="auto", choices=["auto", "pyttsx3", "say", "espeak-ng", "espeak"])
    p.add_argument("--voice", default=None, help="单讲述人默认声音")
    p.add_argument("--speakers", default=None, help="多讲述人音色池，逗号分隔，如: " +
                     "voiceA,voiceB,voiceC")
    p.add_argument("--speaker-mode", default="single", choices=["single", "page", "segment"],
                   help="single=固定单一讲述人, page=按页轮换, segment=按段轮换")
    p.add_argument("--speaker-segment-mode", default="page", choices=["page", "segment"],
                   help="配音文本切分方式：page 按页一句, segment 按段（按标点）")
    p.add_argument("--tts-rate", type=int, default=160)

    p.add_argument("--subtitles", default="none", choices=["none", "srt", "hard", "both"],
                   help="字幕输出：srt（字幕文件）、hard（硬字幕）、both")
    p.add_argument("--bgm", default=None, help="可选背景音乐文件（mp3/wav）")
    p.add_argument("--bgm-volume", type=float, default=0.18, help="背景音乐音量倍数，默认 0.18")
    p.set_defaults(func=render_command)

    e = sub.add_parser("edit", help="基础视频编辑")
    e.add_argument("input", help="输入 mp4")
    e.add_argument("output", help="输出 mp4")
    e.add_argument("--start", default=None, help="开始时间，如 00:00:03")
    e.add_argument("--end", default=None, help="结束时间，如 00:00:10")
    e.add_argument("--crop", default=None, help="裁剪，例如 w:h:x:y")
    e.add_argument("--scale", default=None, help="缩放，例如 1280x720")
    e.add_argument("--fps", type=int, default=0, help="重新设置帧率")
    e.set_defaults(func=edit_command)

    return parser


def main() -> int:
    parser = build_parser()
    args = parser.parse_args()
    try:
        return int(args.func(args))
    except Exception as e:
        raise SystemExit(f"[cutcli] 错误: {e}")


if __name__ == "__main__":
    raise SystemExit(main())
