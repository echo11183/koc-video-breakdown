---
name: koc-video-breakdown
description: KOC对标视频分镜拆解分析工具。当用户需要对KOC/达人带货视频进行分镜拆解、对标分析时使用。触发词：拆解视频、KOC分析、视频分镜、对标视频、视频拆解、分镜分析。该技能自动检测视频场景切换、提取关键帧、通过AI分析每个分镜的画面内容（场景、光感、真人动作表情），最终生成含截图的Excel分镜拆解表。支持单视频和多视频批量处理，多视频时每个视频占一个Sheet。
---

# KOC 视频对标拆解

## Overview

对 KOC/达人带货视频进行分镜拆解，自动检测场景切换点，截取每个分镜的完整画面帧，调用视觉模型（GLM-4V-Flash）分析画面内容，最终输出含嵌入截图的 Excel 拆解表格。

**支持单视频和多视频批量处理**：多个视频输出到同一个 Excel，每个视频占一个独立 Sheet。

---

## 输出格式标准（已定型，必须严格遵守）

### Excel 表格列结构

每个 Sheet 的列结构一致：

| 列 | 列名 | 列宽（字符数） | 内容说明 |
|---|---|---|---|
| A | 序号 | 6 | 行序号，居中对齐 |
| B | 时长区间 | 16 | 格式 `MM:SS-MM:SS`，居中对齐 |
| C | 画面参考 | 32 | 嵌入完整截图，图片 **严格在单元格内不溢出** |
| D | 画面内容 | 55 | 6标签格式文本，左对齐、自动换行 |

### 截图嵌入规范

- **图片目标宽度**：240px（`img_target_width=240`）
- **图片高度**：按原始比例自动计算，不裁剪不压扁
- **行高**：图片显示高度 × 0.75pt/px + 20pt padding，确保完整呈现
- **锚定方式**：默认 OneCellAnchor（`ws.add_image(img, "C{row_idx}")`），图片固定在单元格左上角
- **原则**：一张图片 = 一个单元格，不溢出、不重叠、不遮挡相邻行/列
- **竖屏视频注意**：9:16 视频按 240px 宽度缩放后高度约 427px，行高约 340pt，一行约占半屏，这是正常现象

### 画面内容 6 标签格式（必须严格按此顺序输出）

每个分镜的画面内容必须严格包含 6 个标签，按固定顺序排列：

```
【场景】色彩鲜艳的文创店/杂货铺，黄色地面、蓝绿色瓷砖墙面、红绿撞色家具
【光感】室内明亮均匀照明，光线充足，高饱和度色彩
【动作】主出镜者以自拍视角手持圆形团扇（印有"扇除烦闷"字样），朋友站在左后方入镜
【表情】主出镜者甜美微笑直视镜头；朋友微笑看向镜头
【文案】"扇除烦闷"
【镜头】近景，自拍视角，两人同框
```

各标签分析要求：
- **场景**：描述环境、空间、背景元素、色彩风格
- **光感**：描述光源类型、亮度、色调、氛围
- **动作**：描述真人出镜的动作、姿势、手持物品
- **表情**：描述真人表情、眼神、情绪状态
- **文案**：提取画面中出现的一切文字内容，无文字则写"无"
- **镜头**：描述景别、视角、构图方式

### 表头样式

- 橙色背景（`E67E22`），白色加粗字体，居中对齐

### Sheet 命名规则

多视频模式下，每个视频占一个 Sheet，命名规则如下：
- **Sheet 名称**：用视频文件名（去掉扩展名）作为 Sheet 标题
- **名称清洗**：移除非法字符（`\ / * ? : [ ]`），截断至 31 字符
- **名称冲突**：同名视频自动加编号后缀（如 `视频名_1`、`视频名_2`）
- **单视频模式**：Sheet 名固定为 "KOC对标拆解"（向后兼容）

### 参数默认值

| 参数 | 默认值 | 说明 |
|---|---|---|
| `--threshold` | 0.3 | 分镜检测灵敏度，居中值 |
| `--img-width` | 240 | 截图显示宽度（像素），**已定型，不建议修改** |
| `--quiet` | True（默认静默） | 只输出摘要信息，节省 WorkBuddy Credits |
| `--verbose` | False | 打印详细日志，适合 CLI 独立使用 |
| C 列宽度 | 32 字符 | 与 240px 图片宽度匹配（1字符≈7.6像素） |

---

## Workflow

### 前置条件

1. **智谱 API Key**：用户须提供智谱开放平台 API Key（用于调用 GLM-4V-Flash 视觉模型）。若无，引导用户前往 https://open.bigmodel.cn 注册获取免费额度。
2. **ffmpeg**：系统须安装 ffmpeg 和 ffprobe。脚本内置自动检测逻辑（PATH → WinGet → 剪映 → 常见路径），若未找到则提示安装。
3. **openpyxl + Pillow**：Python 包，用于生成含嵌入图片的 Excel 和读取图片原始尺寸。安装方式：
   ```bash
   pip install openpyxl Pillow
   ```
   或在 WorkBuddy 管理的 venv 中安装：
   ```bash
   <venv_python> -m pip install openpyxl Pillow
   ```

### Step 1: 确认输入

接收用户提供的本地视频文件路径（可单个或多个）和智谱 API Key。

**单视频**：
```bash
python koc_breakdown.py video1.mp4 --api-key YOUR_KEY
```

**多视频**：
```bash
python koc_breakdown.py video1.mp4 video2.mp4 video3.mp4 --api-key YOUR_KEY
```

**静默模式**（WorkBuddy 调用时默认）：
```bash
python koc_breakdown.py video1.mp4 --api-key YOUR_KEY --quiet
```

**详细模式**（CLI 独立使用时查看日志）：
```bash
python koc_breakdown.py video1.mp4 --api-key YOUR_KEY --verbose
```

若用户未提供 API Key，主动询问。首次使用时将 Key 存入 Skill 上下文，后续复用。

### Step 2: 环境准备

确认 Python 环境、依赖包和 ffmpeg 可用。脚本会自动检测 ffmpeg，无需手动配置。

### Step 3: 执行拆解脚本

运行 `scripts/koc_breakdown.py`，传入视频路径和 API Key。

**重要**：WorkBuddy 调用时使用 `--quiet` 模式（默认），脚本只输出摘要信息：
```
[分镜检测] 80 个分镜
[截帧完成] 80 帧
[分析进度] 80/80
[完成] Excel: /path/to/output.xlsx
[耗时] 120.5s | 80 分镜
```

这大幅减少了 Bash 输出进入对话历史的 token 数量，节省 WorkBuddy Credits。

**独立 CLI 使用**时可用 `--verbose` 查看每帧详细分析过程。

### Step 4: 检查与交付

1. 确认 Excel 文件生成成功
2. 检查画面内容是否按 6 标签格式输出
3. 确认截图已嵌入 Excel 且不溢出单元格
4. 多视频时确认每个视频有独立 Sheet，Sheet 名称正确
5. 向用户交付 Excel 文件路径

---

## 独立 CLI 使用（不依赖 WorkBuddy）

本 Skill 的核心脚本可以直接作为命令行工具使用，无需 WorkBuddy Agent。

```bash
# 安装依赖
pip install openpyxl Pillow

# 确保系统有 ffmpeg（macOS: brew install ffmpeg, Windows: winget install ffmpeg）

# 单视频分析
python scripts/koc_breakdown.py /path/to/video.mp4 --api-key YOUR_ZHIPU_KEY --verbose

# 多视频批量分析
python scripts/koc_breakdown.py video1.mp4 video2.mp4 video3.mp4 --api-key YOUR_ZHIPU_KEY

# 调整分镜灵敏度（快节奏视频用 0.2，慢节奏用 0.4）
python scripts/koc_breakdown.py video.mp4 --api-key YOUR_KEY --threshold 0.2 --verbose

# 指定输出路径
python scripts/koc_breakdown.py video.mp4 --api-key YOUR_KEY --output /path/to/result.xlsx
```

---

## 异常处理

- **ffmpeg 未安装**：提示安装命令（Windows: winget, macOS: brew, Linux: apt/yum），中止流程
- **API Key 无效/额度不足**：提示用户检查 Key 或充值，提供智谱开放平台链接
- **分析结果格式不规范**：降低 temperature 至 0.05，重新调用
- **视频过短（<2秒）**：提示用户视频长度不足以拆解
- **截图嵌入失败**：检查图片路径和大小，确保不超过 5MB
- **Windows 编码问题**：subprocess 使用二进制模式 + errors="replace" 解码 stderr
- **Sheet 名称冲突**：同名视频自动加编号后缀，无需手动处理
- **视频文件不存在**：逐一检查，发现不存在则报错中止

---

## Resources

### scripts/koc_breakdown.py

核心执行脚本，包含完整流程：
- `find_ffmpeg()` — ffmpeg/ffprobe 路径自动检测（兼容 Windows/macOS/Linux 多种安装方式）
- `detect_scene_changes()` — ffmpeg 分镜检测（二进制解码避免 Windows 编码问题）
- `extract_frames()` — 截取每个分镜中点帧
- `analyze_frame_with_glm4v()` — 调用 GLM-4V-Flash 分析画面（OpenAI 兼容接口）
- `sanitize_sheet_name()` — 清洗视频文件名符合 Excel Sheet 命名规则
- `_write_sheet()` — 向 worksheet 写入表头和数据行（单/多视频共用）
- `generate_excel()` — 生成单视频 Excel（向后兼容）
- `generate_multi_video_excel()` — 生成多视频多 Sheet Excel（自动处理名称冲突）
- `_log()` / `_summary()` — 静默模式日志输出控制

**--quiet 模式**：WorkBuddy 调用时默认开启，只输出摘要行，大幅减少对话历史 token，节省 Credits。
**--verbose 模式**：CLI 独立使用时推荐，输出每帧详细分析过程和结果。

### references/prompt_template.md

GLM-4V-Flash 画面分析 Prompt 模板，含：
- 标准 Prompt 文本
- 6 标签格式定义与示例
- API 调用参数推荐值
- 图片传入方式说明（base64）
- 常见问题处理指南

---

## Credits 消耗参考

| 视频类型 | 分镜数 | GLM-4V-Flash 费用 | WorkBuddy Credits（--quiet） | WorkBuddy Credits（--verbose） |
|---|---|---|---|---|
| 慢节奏短视频 | 5-10 | ¥0（免费） | ~1-3 | ~3-8 |
| 普通节奏短视频 | 15-30 | ¥0（免费） | ~3-8 | ~10-30 |
| 快节奏抖音带货 | 60-80 | ¥0（免费） | ~5-15 | ~50-100 |

**结论**：GLM-4V-Flash 永久免费，WorkBuddy Credits 消耗取决于 Bash 输出量。`--quiet` 模式可将 Credits 消耗降低 80-90%。
