<div align="center">

# pptx2video

### Editable slides. Narrated videos.

Turn PowerPoint slides into narrated videos with animations and captions.<br>
**Edit your slides. Render again.**

[![MIT License](https://img.shields.io/badge/license-MIT-167565?labelColor=586B7B)](LICENSE) [![Python 3.11+](https://img.shields.io/badge/python-3.11%2B-365EA8?labelColor=586B7B)](pyproject.toml) [![Agent Skill](https://img.shields.io/badge/agent_skill-pptx2video-A35236?labelColor=586B7B)](skills/pptx2video/SKILL.md)

[**As a skill**](#use-as-a-skill) · [**Without an LLM**](#use-without-an-llm) · [**MP4 with sound**][demo-mp4] · [**Example PPTX**](examples/workflow-demo/story.pptx)

[![Edit a PowerPoint, render with pptx2video, then edit and render again.][demo-gif]][demo-gif]

*60 seconds: PPTX → pptx2video → video → edit → render again.*

</div>

Edit text, layout, and animations. Rerender to update the video.

Illustrated workflow, real CLI output. [PPTX sources and demo scripts →](examples/workflow-demo/)

## Core contribution

Our **custom protocol** lives inside the PPTX's **OOXML**.

- **Bindings:** stable handles link shapes to narration and Spotlight cues.
- **Hidden extensions:** store script hashes, order, and semantics.
- **Native timing:** effects, durations, and grouping from PowerPoint.

This lets the renderer track edits and rerender without an LLM.

[Protocol details](skills/pptx2video/references/editable_pptx.md#author-notes-and-alt-text) · [Implementation](src/pptx2video/editable_pptx.py)

## Use as a skill

Let Claude Code, Codex, or another compatible agent run the workflow.

```bash
npx skills add ai-nuts/pptx2video --skill pptx2video
```

Ask it to render your PPTX, or use a slash command where supported:

```text
/pptx2video /absolute/path/to/your-slides.pptx
```

Install the [runtime and dependencies](#use-without-an-llm).

## Use without an LLM

Render directly from your terminal. **No LLM or API key required.**

You need **Python 3.11+**, Git, FFmpeg/FFprobe, LibreOffice, and Poppler.

<details>
<summary>Install system dependencies</summary>

Ubuntu / Debian:

```bash
sudo apt-get update
sudo apt-get install -y ffmpeg libreoffice poppler-utils
```

macOS with Homebrew:

```bash
brew install ffmpeg poppler
brew install --cask libreoffice
```

Linux is the reference platform; Windows is preview. [macOS setup →](skills/pptx2video/references/macos.md)

</details>

Install in a Python virtual environment:

```bash
python -m pip install \
  "pptx2video[svg] @ git+https://github.com/ai-nuts/pptx2video.git"
python -m playwright install chromium
pptx2video doctor --svg
```

Download [story.pptx](https://raw.githubusercontent.com/ai-nuts/pptx2video/main/examples/workflow-demo/story.pptx) and render:

```bash
pptx2video render story.pptx demo-output --qa-mode strict
```

Watch `demo-output/video.mp4`.

You also get the editable PPTX, captions, and QA reports.

Edit `demo-output/video.pptx`, then rerender to a **new folder**:

```bash
pptx2video render demo-output/video.pptx demo-output-v2 --qa-mode strict
```

Slides render locally. Edge TTS needs internet access for new narration.

## Prepare your slides

Keep these in your PPTX:

- **Visuals:** edit the slide and install its fonts for consistent output.
- **Narration:** use matching Speaker Notes and Alt Text blocks.
- **Animations:** set supported effects and timing in the Animation Pane.

Example narration block:

```text
## [result-card] Key result
Here is our main result. [[Spotlight] Focus on this detail.]
```

The handle links speech to a shape; `Spotlight` adds a focus cue.

Try the [example PPTX](examples/workflow-demo/story.pptx), or [bootstrap your deck](skills/pptx2video/references/editable_pptx.md#one-time-bootstrap) with a narration script.

## Documentation

- [CLI, voices, and QA options](skills/pptx2video/references/cli.md)
- [Notes and Alt Text guide](skills/pptx2video/references/editable_pptx.md)
- [Supported animations and limitations](skills/pptx2video/references/animations.md#support-matrix)
- [Demo source and reproduction](examples/workflow-demo/)

For bugs, share your OS, doctor output, and a minimal PPTX.

Demo media lives in [ai-nuts/Storage][demo-storage], keeping clones and installs small.

## License

[MIT](LICENSE) · Originated from [ResearchStudio](https://github.com/microsoft/ResearchStudio).

[demo-gif]: https://raw.githubusercontent.com/ai-nuts/Storage/2c4a4ed4a067817b0261d7bd52b9ae6c7edda9c7/ResearchStudio/pptx2video/2026-09-15/workflow-demo.gif
[demo-mp4]: https://raw.githubusercontent.com/ai-nuts/Storage/2c4a4ed4a067817b0261d7bd52b9ae6c7edda9c7/ResearchStudio/pptx2video/2026-09-15/workflow-demo.mp4
[demo-storage]: https://github.com/ai-nuts/Storage/tree/2c4a4ed4a067817b0261d7bd52b9ae6c7edda9c7/ResearchStudio/pptx2video/2026-09-15
