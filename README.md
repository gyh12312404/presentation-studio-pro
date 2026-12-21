# Presentation Studio Pro

用一个题目、一份研究材料或一套旧稿，和 Codex 一起做出可编辑的 PowerPoint。

**[下载 2.0 技能包](https://github.com/gyh12312404/presentation-studio-pro/releases/download/v2.0.0/Presentation-Studio-2.0.zip)** · [使用说明](assets/使用说明.txt) · [场景指南](references/scenarios.md) · [制作工具](references/runtime.md)

## 安装

1. 下载上面的 Release 压缩包并解压。将整个 `presentation-studio-pro` 文件夹放到 Codex 的技能目录，通常是 Windows 的 `%USERPROFILE%\.codex\skills` 或 macOS 和 Linux 的 `~/.codex/skills`。
2. 检查文件路径为 `skills/presentation-studio-pro/SKILL.md`。如果已有同名版本，请先备份。
3. 新开 Codex 会话，输入下面任意一条指令。若技能列表还未更新，重启 Codex。

## 试一试

> $presentation-studio-pro 城市为什么比郊区热？

> $presentation-studio-pro 依据附件做一份 8 分钟科研组会 PPT，区分仿真与实测，准备三个可能的追问。

> $presentation-studio-pro 帮我做个人答辩。先给两个封面方案让我选，保留真实照片。

> $presentation-studio-pro 美化这份旧稿，保留音乐、讲者备注和跳转。先对照检查最复杂的一页。

## 工作方式

根据受众选择结构，核对来源，挑选实拍或原始数据，设计视觉样稿，分层重建可编辑元素，最后检查渲染、备注和导航。可选讲稿、问答和打印版。

- [资料检索与选图](references/research.md) · [视觉设计](references/design.md) · [旧稿与媒体保护](references/fidelity.md)
- [原生重建](references/build.md) · [放映检查](references/review.md) · [虚构示例](assets/)

## 环境与限制

这是 Codex 技能。联网、生图、Office 和渲染能力取决于当前运行环境。安装技能本身无需 API 密钥。配套 Python 脚本可按需使用，依赖见[运行说明](references/runtime.md)。照片、实验原图通常作为独立图片保留。含媒体的演示文稿请在放映设备上实测。使用真实个人资料前请确认授权。
