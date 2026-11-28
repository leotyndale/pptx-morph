<p align="center">
  <img src="assets/banner.svg" alt="pptx-morph banner" width="100%" />
</p>

<p align="center">
  <a href="https://github.com/leotyndale/pptx-morph/actions"><img src="https://img.shields.io/github/actions/workflow/status/leotyndale/pptx-morph/ci.yml?branch=main&style=flat-square" alt="CI"></a>
  <img src="https://img.shields.io/badge/python-3.9%2B-38BDF8?style=flat-square" alt="Python 3.9+">
  <img src="https://img.shields.io/badge/license-MIT-10B981?style=flat-square" alt="MIT License">
  <a href="README_CN.md"><img src="https://img.shields.io/badge/docs-中文文档-6366F1?style=flat-square" alt="中文文档"></a>
</p>

# pptx-morph

**Give `python-pptx` and AI Coding Agents Keynote / QCon-grade native PowerPoint `byObject` Morph animations.**

`python-pptx` builds great static slides, yet lacks native slide-transition and Morph support—so AI-generated presentations often look rigid and lifeless. `pptx-morph` fills that gap with schema-valid OOXML `<p159:morph>` transitions, deterministic `!!` object matching, alpha ghost pre-staging, and high-level conference storyboard builders.

---

## Why `pptx-morph`?

| Capability | Plain `python-pptx` | `pptx-morph` |
| :--- | :--- | :--- |
| Native `p159:morph` (`byObject` / `byWord` / `byChar`) | Not supported | 1-line API + `<mc:Fallback>` (`fade`) |
| Duration control (`p14:dur` e.g. `2000ms` Keynote feel) | Not supported | Configurable millisecond precision |
| Slide cloning with Morph object matching | Manual XML copying | `clone_slide()` preserves `.name` & regenerates IDs |
| Preventing ugly off-screen fly-ins | Manual hacks | `stage_ghost_shape()` / `set_shape_alpha(0)` |
| Conference-ready patterns (TOC, Pillars, Packet Flow) | Build from scratch | Built-in `MorphDeck` builders + CLI |
| AI Agent integration | None | Ready-to-use `skills/pptx-morph/SKILL.md` |

---

## How It Works

<p align="center">
  <img src="assets/morph_architecture.svg" alt="pptx-morph OOXML architecture" width="100%" />
</p>

```mermaid
flowchart LR
  S1["Slide N: Stage !!objects + Ghost alpha=0"] --> Clone["clone_slide() keeps .name, rotates cNvPr id"]
  Clone --> Mutate["Mutate 1 focus group (position / size / alpha)"]
  Mutate --> XML["Inject mc:AlternateContent (p159:morph + p:fade fallback)"]
  XML --> Verify["pptx-morph inspect confirms matched_prev > 0"]
```

---

## Quickstart

### 1. Install

```bash
pip install git+https://github.com/leotyndale/pptx-morph.git
# or local editable install
git clone https://github.com/leotyndale/pptx-morph.git && cd pptx-morph
pip install -e .
```

### 2. Generate the 11-Slide QCon-Style Demo Deck in 1 Second

```bash
pptx-morph demo -o demo_qcon_morph.pptx
pptx-morph inspect demo_qcon_morph.pptx
```

Open `demo_qcon_morph.pptx` in **PowerPoint**, **Keynote**, or **WPS** and hit Play to see smooth 2-second `byObject` TOC indicator sliding, three-pillar spotlighting, and end-to-cloud payload Morphing.

### 3. Patch Any Existing `.pptx` Deck

```bash
pptx-morph patch input.pptx -o morphed.pptx --duration 2000 --option byObject --start-slide 2
```

### 4. Python API

```python
from pptx import Presentation
from pptx_morph import add_morph_transition, clone_slide, set_shape_alpha

prs = Presentation("architecture.pptx")
s1 = prs.slides[0]
s2 = clone_slide(prs, s1, duration_ms=2000)  # automatically attaches byObject Morph
set_shape_alpha(s2.shapes[0], 25)            # spotlight another component
prs.save("architecture_morphed.pptx")
```

---

## Use as an AI Agent Skill (Cursor / Claude Code / Antigravity / Codex)

Copy [`skills/pptx-morph/SKILL.md`](skills/pptx-morph/SKILL.md) into your agent skills directory (e.g., `~/.claude/skills/pptx-morph/` or `.cursor/skills/pptx-morph/`) so your coding agent automatically authors Morph-ready presentations instead of static slides.

---

## Ecosystem

Part of [`leotyndale`](https://github.com/leotyndale)’s open-source engineering toolkit:
- [`mobile-agent-skills`](https://github.com/leotyndale/mobile-agent-skills) — Production mobile engineering skills for AI coding agents
- [`parity-patrol`](https://github.com/leotyndale/parity-patrol) — Low-cost AI H5 vs Native cross-platform visual parity patrol engine
- [`chat-memory-mcp`](https://github.com/leotyndale/chat-memory-mcp) — Local-first Rust CLI & MCP Server unifying Cursor, Antigravity, Codex, and ChatGPT history
- [`EnFloatingView`](https://github.com/leotyndale/EnFloatingView) — Permission-free Android in-app floating window library

## License

MIT © [leotyndale](https://github.com/leotyndale)
