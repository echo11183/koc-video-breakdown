# WorkBuddy Skill 安装指南

## 什么是 WorkBuddy Skill？

WorkBuddy Skill 是 [WorkBuddy](https://www.codebuddy.cn) AI 助手的功能扩展模块。安装后，在 WorkBuddy 对话中输入触发词即可自动执行对应任务，无需手动编写命令。

## 安装方法

### 方法一：git clone（推荐）

```bash
# 将仓库克隆到 WorkBuddy Skills 目录
git clone https://github.com/YOUR_USERNAME/koc-video-breakdown.git ~/.workbuddy/skills/koc-video-breakdown
```

> **Windows 用户**：`~/.workbuddy/skills/` 对应 `C:\Users\你的用户名\.workbuddy\skills\`

### 方法二：手动下载

1. 在 GitHub 页面点击 **Code → Download ZIP**
2. 解压 ZIP 文件
3. 将整个文件夹移动到 `~/.workbuddy/skills/koc-video-breakdown/`
4. 确保 `SKILL.md` 文件在文件夹根目录下（WorkBuddy 通过 SKILL.md 识别 Skill）

### 方法三：WorkBuddy 内安装

如果你已在 WorkBuddy 中安装了 `marketplace-skill-installer` Skill，可以直接在对话中说"安装 koc-video-breakdown skill"，WorkBuddy 会自动搜索并安装。

## 验证安装

安装后，在 WorkBuddy 中输入以下触发词测试：

- "拆解视频"
- "KOC分析"
- "视频分镜"
- "对标视频"

如果 WorkBuddy 正确识别并加载了 Skill 说明，则安装成功。

## 使用方法

在 WorkBuddy 对话中，提供视频文件路径和智谱 API Key：

```
帮我拆解这个视频 /path/to/video.mp4，智谱API Key 是 xxx
```

WorkBuddy 会自动：
1. 读取 Skill 配置
2. 检查依赖（openpyxl、Pillow、ffmpeg）
3. 运行拆解脚本（默认 --quiet 静默模式）
4. 交付生成的 Excel 文件

## 更新 Skill

```bash
cd ~/.workbuddy/skills/koc-video-breakdown
git pull
```

## 卸载 Skill

直接删除 Skill 目录：

```bash
rm -rf ~/.workbuddy/skills/koc-video-breakdown
```
