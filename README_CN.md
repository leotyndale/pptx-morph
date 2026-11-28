<p align="center">
  <img src="assets/banner.svg" alt="pptx-morph banner" width="100%" />
</p>

<p align="center">
  <a href="README.md"><img src="https://img.shields.io/badge/docs-English-38BDF8?style=flat-square" alt="English README"></a>
  <img src="https://img.shields.io/badge/python-3.9%2B-38BDF8?style=flat-square" alt="Python 3.9+">
  <img src="https://img.shields.io/badge/license-MIT-10B981?style=flat-square" alt="MIT License">
</p>

# pptx-morph

**为 `python-pptx` 和 AI 编程助手赋予 Keynote / QCon 级别的 PowerPoint 原生平滑切换（Morph）动效引擎。**

`python-pptx` 生成的 PPT 默认只有生硬的静态翻页，底层并未暴露 PowerPoint 原生的平滑切换（`p159:morph`）与缓动时长控制。`pptx-morph` 补齐了这块关键拼图：通过符合 OOXML 规范的 `<mc:AlternateContent>` 注入、确定性 `!!` 同名对象匹配、幽灵透明度预埋（Ghost Alpha Pre-Staging）以及开箱即用的技术演讲编排器，让 Python 和 AI Agent 生成的技术架构 PPT 拥有接近 Keynote 神奇移动（Magic Move）的放映质感。

---

## 核心特性

- **原生 `p159:morph` 注入**：支持 `byObject` / `byWord` / `byChar`，毫秒级控制 `p14:dur`（默认 2000ms），并自带 `<p:fade/>` 降级兼容，PowerPoint / Keynote / WPS 均可稳定打开。
- **防乱飞安全克隆 (`clone_slide`)**：整页深拷贝背景与图形，严格保留 `.name`（支持 `!!` 显式 Morph 匹配前缀），同时自动重置唯一的 `cNvPr id`，杜绝文件损坏警告。
- **零飞入幽灵预埋 (`stage_ghost_shape` / `set_shape_alpha`)**：新元素在前一帧原位以 `alpha=0` 预埋，下一帧恢复不透明，彻底消除对象从屏幕外突兀飞入的问题。
- **内置技术演讲编排模板 (`MorphDeck`)**：一键生成目录高亮滑动、三支柱聚焦聚光灯、端云数据包流动动画。
- **自带 AI Agent Skill**：[`skills/pptx-morph/SKILL.md`](skills/pptx-morph/SKILL.md) 可直接接入 Cursor、Claude Code、Antigravity 与 Codex。

---

## 快速上手

```bash
git clone https://github.com/leotyndale/pptx-morph.git && cd pptx-morph
pip install -e .

# 1. 一键生成 11 页 QCon 风格 Morph 演示文稿
pptx-morph demo -o demo_qcon_morph.pptx

# 2. 检查每一页的 Morph 过渡与同名对象匹配情况
pptx-morph inspect demo_qcon_morph.pptx

# 3. 给已有静态 .pptx 批量注入 2 秒 byObject Morph
pptx-morph patch input.pptx -o morphed.pptx --duration 2000 --option byObject
```

---

## 开源协议

MIT © [leotyndale](https://github.com/leotyndale)
