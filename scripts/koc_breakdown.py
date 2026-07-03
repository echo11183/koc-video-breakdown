#!/usr/bin/env python3
"""
KOC Video Breakdown - 对标视频分镜拆解分析工具

流程:
1. ffmpeg 检测分镜切换点 → 生成时间区间
2. ffmpeg 为每个分镜截取完整帧
3. 调用 GLM-4V-Flash 分析每帧画面内容
4. openpyxl 生成 Excel（含嵌入截图）

输出 Excel 列:
  A: 序号
  B: 时长区间
  C: 画面参考（嵌入截图）
  D: 画面内容（6标签格式文本）

用法:
  # 单视频（详细模式）
  python koc_breakdown.py video1.mp4 --api-key YOUR_KEY

  # 多视频（静默模式，适合 WorkBuddy Skill 调用）
  python koc_breakdown.py video1.mp4 video2.mp4 --api-key YOUR_KEY --quiet
"""

import argparse
import base64
import glob
import json
import os
import platform
import re
import subprocess
import sys
import tempfile
import time
from pathlib import Path

# ── 全局配置 ──────────────────────────────────────────────────

QUIET_MODE = False  # 静默模式开关，由 --quiet 参数控制


def _log(msg):
    """输出日志信息。静默模式下只输出关键摘要。"""
    if not QUIET_MODE:
        print(msg)


def _summary(msg):
    """输出摘要信息。即使在静默模式下也会输出。"""
    print(msg)


# ── ffmpeg 路径自动检测 ───────────────────────────────────────

def find_ffmpeg():
    """自动检测系统中的 ffmpeg 和 ffprobe 路径（兼容 Windows 多种安装方式）。"""
    # 1. 尝试 PATH 中直接查找
    for name in ["ffmpeg", "ffprobe"]:
        try:
            result = subprocess.run([name, "-version"], capture_output=True, text=True, timeout=5)
            if result.returncode == 0:
                return name  # PATH 中可用，直接返回命令名
        except (FileNotFoundError, subprocess.TimeoutExpired):
            pass

    # 2. Windows: 搜索 WinGet 安装路径
    if platform.system() == "Windows":
        winget_base = os.path.expandvars(r"%LOCALAPPDATA%\Microsoft\WinGet\Packages")
        if os.path.isdir(winget_base):
            for pkg_dir in os.listdir(winget_base):
                if "ffmpeg" in pkg_dir.lower() or "FFmpeg" in pkg_dir:
                    for root, dirs, files in os.walk(os.path.join(winget_base, pkg_dir)):
                        exe_map = {}
                        for f in files:
                            if f.lower() == "ffmpeg.exe":
                                exe_map["ffmpeg"] = os.path.join(root, f)
                            elif f.lower() == "ffprobe.exe":
                                exe_map["ffprobe"] = os.path.join(root, f)
                        if "ffmpeg" in exe_map and "ffprobe" in exe_map:
                            return exe_map

        # 3. 搜索剪映等常见软件自带的 ffmpeg
        jianying_dirs = glob.glob(os.path.expandvars(r"%LOCALAPPDATA%\JianyingPro\Apps\*\ffmpeg.exe"))
        if jianying_dirs:
            jianying_ffmpeg = jianying_dirs[0]
            jianying_base = os.path.dirname(jianying_ffmpeg)
            jianying_ffprobe = os.path.join(jianying_base, "ffprobe.exe")
            if os.path.exists(jianying_ffprobe):
                return {"ffmpeg": jianying_ffmpeg, "ffprobe": jianying_ffprobe}

    # 4. macOS/Linux: 常见路径
    common_paths = [
        "/usr/local/bin/ffmpeg", "/usr/bin/ffmpeg",
        "/opt/homebrew/bin/ffmpeg"
    ]
    for p in common_paths:
        if os.path.exists(p):
            ffprobe_p = p.replace("ffmpeg", "ffprobe")
            if os.path.exists(ffprobe_p):
                return {"ffmpeg": p, "ffprobe": ffprobe_p}

    return None  # 未找到


# 全局 ffmpeg/ffprobe 路径（初始化时检测一次）
FFMPEG_BIN = find_ffmpeg()


def _ffmpeg_cmd():
    """返回 ffmpeg 命令/路径。"""
    if FFMPEG_BIN is None:
        _summary("错误: 未找到 ffmpeg，请先安装。")
        _summary("  Windows: winget install ffmpeg")
        _summary("  macOS:   brew install ffmpeg")
        _summary("  Linux:   sudo apt install ffmpeg / sudo yum install ffmpeg")
        sys.exit(1)
    if isinstance(FFMPEG_BIN, dict):
        return FFMPEG_BIN["ffmpeg"]
    return FFMPEG_BIN  # PATH 中直接可用


def _ffprobe_cmd():
    """返回 ffprobe 命令/路径。"""
    if FFMPEG_BIN is None:
        _summary("错误: 未找到 ffprobe，请先安装。")
        sys.exit(1)
    if isinstance(FFMPEG_BIN, dict):
        return FFMPEG_BIN["ffprobe"]
    return "ffprobe"


# ── ffmpeg 分镜检测 ──────────────────────────────────────────

def detect_scene_changes(video_path, threshold=0.3):
    """
    使用 ffmpeg scene detection 检测画面切换点。
    threshold: 0~1, 居中灵敏度约 0.3
    返回: [(start_time, end_time), ...] 分镜时间区间列表
    """
    cmd = [
        _ffmpeg_cmd(), "-i", video_path,
        "-filter:v", f"select='gt(scene,{threshold})',showinfo",
        "-f", "null", "-"
    ]
    result = subprocess.run(cmd, capture_output=True, timeout=300)

    # 从 stderr 中提取 pts_time（Windows ffmpeg 输出为 GBK 编码，用 errors='replace' 容错）
    timestamps = []
    pts_pattern = re.compile(r"pts_time:(\d+\.?\d*)")
    stderr_text = result.stderr.decode("gbk", errors="replace") if result.stderr else ""
    for line in stderr_text.split("\n"):
        match = pts_pattern.search(line)
        if match:
            ts = float(match.group(1))
            timestamps.append(ts)

    # 获取视频总时长
    duration_cmd = [
        _ffprobe_cmd(), "-v", "error",
        "-show_entries", "format=duration",
        "-of", "default=noprint_wrappers=1:nokey=1",
        video_path
    ]
    dur_result = subprocess.run(duration_cmd, capture_output=True, timeout=30)
    stdout_text = dur_result.stdout.decode("gbk", errors="replace") if dur_result.stdout else ""
    total_duration = float(stdout_text.strip())

    # 构建分镜区间
    boundaries = [0.0] + sorted(set(timestamps)) + [total_duration]
    scenes = []
    for i in range(len(boundaries) - 1):
        start = boundaries[i]
        end = boundaries[i + 1]
        # 过滤掉极短分镜（<0.5秒）
        if end - start >= 0.5:
            scenes.append((start, end))

    # 如果没有任何场景切换，整段作为单一分镜
    if not scenes:
        scenes.append((0.0, total_duration))

    return scenes


def format_timestamp(seconds):
    """将秒数格式化为 MM:SS"""
    mins = int(seconds) // 60
    secs = int(seconds) % 60
    return f"{mins:02d}:{secs:02d}"


# ── 截帧 ──────────────────────────────────────────────────────

def extract_frames(video_path, scenes, output_dir):
    """
    为每个分镜截取中点时刻的完整帧。
    返回: [(frame_path, start, end), ...]
    """
    frames_info = []
    for i, (start, end) in enumerate(scenes):
        mid_time = (start + end) / 2
        frame_path = os.path.join(output_dir, f"scene_{i+1:03d}.png")
        cmd = [
            _ffmpeg_cmd(), "-ss", str(mid_time),
            "-i", video_path,
            "-frames:v", "1",
            "-q:v", "2",
            "-y", frame_path
        ]
        subprocess.run(cmd, capture_output=True, timeout=30)
        if os.path.exists(frame_path):
            frames_info.append((frame_path, start, end))

    return frames_info


# ── GLM-4V-Flash 视觉分析 ─────────────────────────────────────

PROMPT_TEMPLATE = """你是一位短视频视觉分析专家。请分析这张图片，并严格按以下固定格式输出，每个标签都必须出现，不要遗漏：

【场景】
【光感】
【动作】
【表情】
【文案】
【镜头】

分析要求：
- 场景：描述环境、空间、背景元素、色彩风格，如"色彩鲜艳的文创店/杂货铺，黄色地面、蓝绿色瓷砖墙面、红绿撞色家具"
- 光感：描述光源类型、亮度、色调、氛围，如"室内明亮均匀照明，光线充足，高饱和度色彩"
- 动作：描述真人出镜的动作、姿势、手持物品，如"主出镜者以自拍视角手持圆形团扇（印有'扇除烦闷'字样），朋友站在左后方入镜"
- 表情：描述真人表情、眼神、情绪状态，如"主出镜者甜美微笑直视镜头；朋友微笑看向镜头"
- 文案：提取画面中出现的一切文字内容，无文字则写"无"
- 镜头：描述景别、视角、构图方式，如"近景，自拍视角，两人同框"

请直接输出分析结果，不要加任何前缀或解释性文字。"""


def analyze_frame_with_glm4v(frame_path, api_key, base_url="https://open.bigmodel.cn/api/paas/v4"):
    """
    调用 GLM-4V-Flash 分析单帧画面。
    返回: 画面内容文本（6标签格式）
    """
    # 读取图片并转为 base64
    with open(frame_path, "rb") as f:
        image_data = base64.b64encode(f.read()).decode("utf-8")

    # 构建请求（OpenAI 兼容接口）
    import urllib.request
    import json as _json

    payload = {
        "model": "glm-4v-flash",
        "messages": [
            {
                "role": "user",
                "content": [
                    {
                        "type": "image_url",
                        "image_url": {
                            "url": f"data:image/png;base64,{image_data}"
                        }
                    },
                    {
                        "type": "text",
                        "text": PROMPT_TEMPLATE
                    }
                ]
            }
        ],
        "temperature": 0.1,
        "max_tokens": 1024
    }

    url = f"{base_url}/chat/completions"
    headers = {
        "Content-Type": "application/json",
        "Authorization": f"Bearer {api_key}"
    }

    req = urllib.request.Request(
        url,
        data=_json.dumps(payload).encode("utf-8"),
        headers=headers,
        method="POST"
    )

    try:
        with urllib.request.urlopen(req, timeout=60) as resp:
            result = _json.loads(resp.read().decode("utf-8"))
            content = result["choices"][0]["message"]["content"]
            return content.strip()
    except Exception as e:
        return f"[分析失败: {str(e)}]"


# ── Excel 生成 ────────────────────────────────────────────────

def sanitize_sheet_name(name):
    """
    清洗视频文件名使其符合 Excel Sheet 名称规则。
    Sheet 名称限制：最长31字符，不能含 \\ / * ? : [ ]
    """
    # 移除非法字符
    name = re.sub(r'[\\/*?:[\]]', '', name)
    # 去除前后空格
    name = name.strip()
    # 截断至 31 字符
    name = name[:31]
    # 如果为空，给默认名
    if not name:
        name = f"视频{time.strftime('%H%M%S')}"
    return name


def _write_sheet(ws, frames_info, img_target_width, col_widths=None):
    """
    向指定 worksheet 写入表头和数据行（含嵌入截图）。
    内部复用函数，单视频和多视频模式共用。
    """
    from openpyxl.drawing.image import Image
    from openpyxl.styles import Font, PatternFill, Alignment
    from PIL import Image as PILImage

    # 列宽设置
    if col_widths is None:
        col_widths = {"A": 6, "B": 16, "C": 32, "D": 55}
    for col_letter, width in col_widths.items():
        ws.column_dimensions[col_letter].width = width

    # ── 表头 ──
    header_fill = PatternFill(start_color="E67E22", end_color="E67E22", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    header_align = Alignment(horizontal="center", vertical="center")

    headers = ["序号", "时长区间", "画面参考", "画面内容"]
    for col_idx, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_align

    PT_PER_PX = 0.75   # 96 DPI 下 1px ≈ 0.75pt

    # ── 数据行 ──
    for row_idx, (frame_path, start, end, content) in enumerate(frames_info, 2):
        # A: 序号
        cell_a = ws.cell(row=row_idx, column=1, value=row_idx - 1)
        cell_a.alignment = Alignment(horizontal="center", vertical="center")

        # B: 时长区间
        time_range = f"{format_timestamp(start)}-{format_timestamp(end)}"
        cell_b = ws.cell(row=row_idx, column=2, value=time_range)
        cell_b.alignment = Alignment(horizontal="center", vertical="center")

        # C: 嵌入截图 — 默认单元格锚定，图片尺寸 ≤ 单元格尺寸，不溢出
        if os.path.exists(frame_path):
            pil_img = PILImage.open(frame_path)
            orig_w, orig_h = pil_img.size
            pil_img.close()

            scale = img_target_width / orig_w
            display_w = img_target_width
            display_h = int(orig_h * scale)

            img = Image(frame_path)
            img.width = display_w
            img.height = display_h

            # 行高 = 图片显示高度 + padding，确保图片完全在单元格内
            ws.row_dimensions[row_idx].height = display_h * PT_PER_PX + 20

            # 默认 OneCellAnchor：图片左上角固定在 C{row_idx} 单元格内
            ws.add_image(img, f"C{row_idx}")

        # D: 画面内容
        cell_d = ws.cell(row=row_idx, column=4, value=content)
        cell_d.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)


def generate_excel(frames_info, output_path, img_target_width=240, col_widths=None):
    """
    生成单视频 Excel 文件（向后兼容）。
    frames_info: [(frame_path, start, end, content_text), ...]
    """
    from openpyxl import Workbook

    wb = Workbook()
    ws = wb.active
    ws.title = "KOC对标拆解"

    _write_sheet(ws, frames_info, img_target_width, col_widths)

    wb.save(output_path)
    return output_path


def generate_multi_video_excel(all_video_data, output_path, img_target_width=240):
    """
    生成多视频 Excel 文件，每个视频占一个 Sheet。
    all_video_data: [{"sheet_name": str, "frames_info": [(frame_path, start, end, content), ...]}, ...]
    Sheet 名称用视频文件名（清洗后），最长31字符。
    """
    from openpyxl import Workbook

    wb = Workbook()
    # 删除默认空 Sheet
    wb.remove(wb.active)

    # 处理 Sheet 名称冲突：同名视频加编号后缀
    seen_names = {}
    for video_data in all_video_data:
        base_name = video_data["sheet_name"]
        if base_name in seen_names:
            seen_names[base_name] += 1
            final_name = f"{base_name[:28]}_{seen_names[base_name]}"
        else:
            seen_names[base_name] = 0
            final_name = base_name

        ws = wb.create_sheet(title=final_name)
        _write_sheet(ws, video_data["frames_info"], img_target_width)

    wb.save(output_path)
    return output_path


# ── 主流程 ────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(description="KOC对标视频分镜拆解分析（支持单视频和多视频）")
    parser.add_argument("videos", nargs="+", help="本地视频文件路径（可传入多个）")
    parser.add_argument("--api-key", required=True, help="智谱 GLM API Key")
    parser.add_argument("--base-url", default="https://open.bigmodel.cn/api/paas/v4",
                        help="GLM API base URL")
    parser.add_argument("--threshold", type=float, default=0.3,
                        help="分镜检测灵敏度阈值 (0~1, 居中约0.3)")
    parser.add_argument("--output", default=None,
                        help="输出 Excel 文件路径（默认: 第一个视频同目录下）")
    parser.add_argument("--img-width", type=int, default=240,
                        help="Excel 中截图显示宽度（像素），高度按比例自动计算。默认240px，已定型标准不建议修改")
    parser.add_argument("--quiet", action="store_true", default=True,
                        help="静默模式：只输出摘要信息（分镜数、耗时、文件路径），不打印每帧详细分析。默认开启。")
    parser.add_argument("--verbose", dest="quiet", action="store_false",
                        help="详细模式：打印每帧分析过程和结果。适合命令行独立使用时查看详细日志。")
    args = parser.parse_args()

    # 设置全局静默模式
    global QUIET_MODE
    QUIET_MODE = args.quiet

    # 验证所有视频文件存在
    for video_path in args.videos:
        if not os.path.exists(video_path):
            _summary(f"错误: 视频文件不存在 - {video_path}")
            sys.exit(1)

    video_count = len(args.videos)
    start_time = time.time()

    # 输出路径默认取第一个视频同目录
    if args.output is None:
        first_video = args.videos[0]
        video_dir = os.path.dirname(first_video) or "."
        if video_count == 1:
            video_name = Path(first_video).stem
            args.output = os.path.join(video_dir, f"{video_name}_KOC拆解.xlsx")
        else:
            args.output = os.path.join(video_dir, f"KOC多视频拆解.xlsx")

    # ── 单视频模式 ──
    if video_count == 1:
        video_path = args.videos[0]
        temp_dir = tempfile.mkdtemp(prefix="koc_breakdown_")
        _log(f"临时截帧目录: {temp_dir}")

        _log("Step 1: 检测分镜切换点...")
        scenes = detect_scene_changes(video_path, threshold=args.threshold)
        _log(f"  检测到 {len(scenes)} 个分镜")
        _summary(f"[分镜检测] {len(scenes)} 个分镜")

        _log("Step 2: 截取分镜代表帧...")
        frames_info = extract_frames(video_path, scenes, temp_dir)
        _log(f"  成功截取 {len(frames_info)} 帧")
        _summary(f"[截帧完成] {len(frames_info)} 帧")

        _log("Step 3: 调用 GLM-4V-Flash 分析画面内容...")
        analyzed_frames = []
        for i, (frame_path, start, end) in enumerate(frames_info):
            _log(f"  分析第 {i+1}/{len(frames_info)} 帧...")
            content = analyze_frame_with_glm4v(frame_path, args.api_key, args.base_url)
            analyzed_frames.append((frame_path, start, end, content))
            # 静默模式下只输出进度百分比
            if QUIET_MODE and (i + 1) % 5 == 0 or i + 1 == len(frames_info):
                _summary(f"[分析进度] {i+1}/{len(frames_info)}")

        _log("Step 4: 生成 Excel 文件...")
        output_path = generate_excel(analyzed_frames, args.output, img_target_width=args.img_width)

        elapsed = time.time() - start_time
        _summary(f"[完成] Excel: {output_path}")
        _summary(f"[耗时] {elapsed:.1f}s | {len(scenes)} 分镜 | 截帧目录: {temp_dir}")

    # ── 多视频模式 ──
    else:
        all_video_data = []
        _summary(f"[开始] 共 {video_count} 个视频待处理")

        for v_idx, video_path in enumerate(args.videos, 1):
            video_name = Path(video_path).stem
            sheet_name = sanitize_sheet_name(video_name)
            _log(f"\n===== 视频 {v_idx}/{video_count}: {video_name} =====")

            temp_dir = tempfile.mkdtemp(prefix=f"koc_breakdown_v{v_idx}_")
            _log(f"临时截帧目录: {temp_dir}")

            _log("  Step 1: 检测分镜切换点...")
            scenes = detect_scene_changes(video_path, threshold=args.threshold)
            _log(f"  检测到 {len(scenes)} 个分镜")
            _summary(f"[视频{v_idx}] {len(scenes)} 个分镜")

            _log("  Step 2: 截取分镜代表帧...")
            frames_info = extract_frames(video_path, scenes, temp_dir)
            _log(f"  成功截取 {len(frames_info)} 帧")

            _log("  Step 3: 调用 GLM-4V-Flash 分析画面内容...")
            analyzed_frames = []
            for i, (frame_path, start, end) in enumerate(frames_info):
                _log(f"  分析第 {i+1}/{len(frames_info)} 帧...")
                content = analyze_frame_with_glm4v(frame_path, args.api_key, args.base_url)
                analyzed_frames.append((frame_path, start, end, content))
                if QUIET_MODE and (i + 1) % 5 == 0 or i + 1 == len(frames_info):
                    _summary(f"[视频{v_idx}] 分析进度 {i+1}/{len(frames_info)}")

            all_video_data.append({
                "sheet_name": sheet_name,
                "frames_info": analyzed_frames
            })
            _log(f"  视频 {v_idx} 完成！截帧保留在: {temp_dir}")

        # Step 4: 生成多 Sheet Excel
        _log("\nStep 4: 生成多 Sheet Excel 文件...")
        output_path = generate_multi_video_excel(all_video_data, args.output, img_target_width=args.img_width)

        elapsed = time.time() - start_time
        _summary(f"[完成] Excel: {output_path}")
        _summary(f"[耗时] {elapsed:.1f}s | {video_count} 个视频 | {video_count} 个 Sheet")


if __name__ == "__main__":
    main()
