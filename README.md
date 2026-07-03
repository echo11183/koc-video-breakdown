# KOC 视频对标拆解

> 对 KOC/达人带货视频进行自动分镜拆解，生成含嵌入截图的 Excel 拆解表

## 功能概述

将一个或多个本地视频自动拆解为分镜片段，对每个分镜截取关键帧画面并调用 AI 视觉模型进行 6 维度分析（场景、光感、动作、表情、文案、镜头），最终输出一份结构化的 Excel 表格。

**核心特点：**

- 🔍 **全自动分镜检测**：基于 ffmpeg 场景切换检测，无需手动标注
- 🖼️ **截图嵌入 Excel**：每个分镜的完整截图直接嵌入表格单元格，不溢出不遮挡
- 🏷️ **6 标签结构化分析**：【场景】【光感】【动作】【表情】【文案】【镜头】
- 💰 **零 API 费用**：使用智谱 GLM-4V-Flash（永久免费视觉模型）
- 🎬 **多视频批量处理**：多个视频输出到同一 Excel，每个视频占一个 Sheet
- 📊 **CLI 独立使用**：不依赖 WorkBuddy，可直接作为命令行工具运行

## 输出效果

Excel 表格示例：

| 序号 | 时长区间 | 画面参考 | 画面内容 |
|:---:|:---:|:---:|:---|
| 1 | 00:00-00:03 | [嵌入截图] | 【场景】色彩鲜艳的文创店/杂货铺，黄色地面...<br>【光感】室内明亮均匀照明...<br>【动作】主出镜者手持团扇...<br>【表情】甜美微笑直视镜头...<br>【文案】"扇除烦闷"<br>【镜头】近景，自拍视角 |
| 2 | 00:03-00:08 | [嵌入截图] | ... |

## 快速开始

### 前置条件

1. **Python 3.8+**
2. **ffmpeg**（场景检测和截帧）
   ```bash
   # macOS
   brew install ffmpeg

   # Windows
   winget install ffmpeg

   # Linux
   sudo apt install ffmpeg
   ```
3. **智谱 API Key**（免费获取）：前往 [open.bigmodel.cn](https://open.bigmodel.cn) 注册，获得免费额度

### 安装依赖

```bash
pip install openpyxl Pillow
```

### 基本使用

```bash
# 单视频分析（详细模式，查看每帧分析过程）
python scripts/koc_breakdown.py video.mp4 --api-key YOUR_ZHIPU_KEY --verbose

# 多视频批量分析（每个视频一个 Sheet）
python scripts/koc_breakdown.py video1.mp4 video2.mp4 --api-key YOUR_ZHIPU_KEY --verbose

# 调整分镜灵敏度（快节奏视频用 0.2，慢节奏用 0.4）
python scripts/koc_breakdown.py video.mp4 --api-key YOUR_KEY --threshold 0.2 --verbose

# 指定输出路径
python scripts/koc_breakdown.py video.mp4 --api-key YOUR_KEY --output result.xlsx --verbose
```

### 静默模式（适合自动化调用）

```bash
# --quiet 模式只输出摘要信息，不打印每帧详细分析
python scripts/koc_breakdown.py video.mp4 --api-key YOUR_KEY --quiet
```

输出示例：
```
[分镜检测] 80 个分镜
[截帧完成] 80 帧
[分析进度] 80/80
[完成] Excel: /path/to/output.xlsx
[耗时] 120.5s | 80 分镜
```

## WorkBuddy Skill 安装

如果你使用 [WorkBuddy](https://www.codebuddy.cn) AI 助手，可以将本项目作为 Skill 安装，实现一句话触发视频拆解：

```bash
# 方法一：git clone
git clone https://github.com/YOUR_USERNAME/koc-video-breakdown.git ~/.workbuddy/skills/koc-video-breakdown

# 方法二：手动下载
# 1. 下载本项目 ZIP 并解压
# 2. 将文件夹移动到 ~/.workbuddy/skills/koc-video-breakdown/
# 3. 确保 SKILL.md 在根目录下
```

安装后，在 WorkBuddy 中输入"拆解视频"、"视频分镜"等关键词即可自动触发。

详见 [install.md](install.md)。

## 画面内容 6 标签格式

每个分镜的分析结果严格按以下 6 个标签输出：

| 标签 | 分析维度 | 示例 |
|---|---|---|
| 【场景】 | 环境、空间、背景元素、色彩风格 | 色彩鲜艳的文创店/杂货铺，黄色地面、蓝绿色瓷砖墙面 |
| 【光感】 | 光源类型、亮度、色调、氛围 | 室内明亮均匀照明，光线充足，高饱和度色彩 |
| 【动作】 | 真人出镜动作、姿势、手持物品 | 主出镜者以自拍视角手持圆形团扇 |
| 【表情】 | 真人表情、眼神、情绪状态 | 主出镜者甜美微笑直视镜头 |
| 【文案】 | 画面中出现的文字内容 | "扇除烦闷" |
| 【镜头】 | 景别、视角、构图方式 | 近景，自拍视角，两人同框 |

## 参数说明

| 参数 | 默认值 | 说明 |
|---|---|---|
| `videos` | 必填 | 本地视频文件路径，可传入多个 |
| `--api-key` | 必填 | 智谱开放平台 API Key |
| `--threshold` | 0.3 | 分镜检测灵敏度（0~1）。快节奏视频建议 0.2，慢节奏建议 0.4 |
| `--output` | 自动 | 输出 Excel 文件路径。单视频默认在视频同目录，多视频默认 `KOC多视频拆解.xlsx` |
| `--img-width` | 240 | 截图显示宽度（px），已定型标准，不建议修改 |
| `--quiet` | True | 静默模式，只输出摘要。适合 WorkBuddy 调用和自动化场景 |
| `--verbose` | False | 详细模式，打印每帧分析过程。适合 CLI 手动使用 |

## 费用说明

| 项目 | 费用 |
|---|---|
| ffmpeg 分镜检测 | ¥0（本地计算） |
| ffmpeg 截帧 | ¥0（本地计算） |
| GLM-4V-Flash 视觉分析 | ¥0（智谱永久免费） |
| Excel 生成 | ¥0（本地计算） |
| **总计** | **¥0** |

速率限制：GLM-4V-Flash 有 QPM 限制（约 10-20 次/分钟），80 分镜的视频约需 8 分钟完成分析环节。

## 项目结构

```
koc-video-breakdown/
├── SKILL.md              # WorkBuddy Skill 描述文件
├── README.md             # 项目说明（本文件）
├── LICENSE               # MIT 开源协议
├── requirements.txt      # Python 依赖
├── install.md            # WorkBuddy Skill 安装指南
├── scripts/
│   └── koc_breakdown.py  # 核心执行脚本
└── references/
    └── prompt_template.md # GLM-4V-Flash Prompt 模板
```

## 常见问题

**Q: ffmpeg 找不到？**
脚本内置自动检测逻辑（PATH → WinGet → 剪映 → 常见路径）。若仍未找到，按上述前置条件安装。

**Q: 智谱 API Key 怎么获取？**
前往 [open.bigmodel.cn](https://open.bigmodel.cn) 注册账号，在 API Keys 页面创建。GLM-4V-Flash 永久免费。

**Q: Excel 打开很慢？**
视频分镜多时 Excel 文件较大（含大量嵌入截图），WPS/Office 需要时间加载图片，耐心等待即可。

**Q: 截图显示不完整？**
确保使用最新版脚本。截图采用 OneCellAnchor 方式锚定在单元格左上角，宽度固定 240px，高度按原始比例自动计算。

**Q: Windows 上 ffmpeg 输出乱码？**
脚本使用二进制模式 + errors="replace" 解码，已兼容 Windows GBK 编码问题。

## License

[MIT](LICENSE)
