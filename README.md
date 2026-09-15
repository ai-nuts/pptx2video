<div align="center">

# pptx2video

### Editable slides. Narrated videos.

Turn your PowerPoint into a narrated video with animations, spotlight cues, and word-aligned captions.<br>
**Edit the PPTX. Render with pptx2video. Share the video. Repeat.**

[![MIT License](https://img.shields.io/badge/license-MIT-167565?labelColor=586B7B)](LICENSE)
[![Python 3.11+](https://img.shields.io/badge/python-3.11%2B-365EA8?labelColor=586B7B)](pyproject.toml)
[![Agent Skill](https://img.shields.io/badge/agent_skill-pptx2video-A35236?labelColor=586B7B)](skills/pptx2video/SKILL.md)

[**Quick start**](#quick-start) · [**Install the skill**](#use-with-an-agent) · [**Watch with sound**][demo-mp4] · [**Example PPTX**](examples/workflow-demo/story.pptx)

[![One-minute workflow: render a PowerPoint with pptx2video, edit its text, layout, narration, and animations, then render the updated video.][demo-gif]][demo-gif]

*60 seconds: PPTX → pptx2video → video → edit → render again.*

</div>

The demo shows an editable deck and its video side by side. Change the text and color, swap two cards, update the narration and Animation Pane, then let **pptx2video** turn those edits into a fresh video. The editor and skill calls are illustrated; both video playbacks come from actual CLI renders. [Explore the source decks and reproduce the demo →](examples/workflow-demo/)

## Keep PowerPoint as your source

Make research talks, lessons, tutorials, and product walkthroughs without rebuilding your presentation in a video editor.

| You control in PowerPoint | pptx2video produces |
| --- | --- |
| **Slide content and layout** | Video rendered from the current PPTX, plus an editable PowerPoint for the next revision |
| **Narration in Notes or Alt Text** | Synthesized speech and word-aligned captions in a band below the slides |
| **Supported Animation Pane effects and timing** | Object reveals paced around the narration |
| **Spotlight phrases** | Focus cues that follow the spoken words |

Use it as a standalone CLI or an agent skill. Ordinary rendering needs **no LLM or API key**; speech is synthesized through Edge TTS. Prepare narration using the [Notes/Alt Text format](#author-narration-in-powerpoint), or start from the included example.

## Quick start

### Install the runtime

You need **Python 3.11+**, Git, **FFmpeg/FFprobe**, **LibreOffice**, and **Poppler** (`pdftoppm`).

<details>
<summary>Install native dependencies on Ubuntu/Debian or macOS</summary>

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

Linux is the reference environment for strict QA. macOS has a native local workflow; Windows support is preview. See the [installation reference](skills/pptx2video/references/cli.md) for platform details.

</details>

In a Python virtual environment:

```bash
python -m pip install "pptx2video[svg] @ git+https://github.com/ai-nuts/pptx2video.git"
python -m playwright install chromium
pptx2video doctor --svg
```

The `svg` extra and Chromium enable SVG rendering. Edge TTS needs network access for fresh narration; slides render locally with LibreOffice. Install your deck's fonts for consistent layout.

### Render your first video

Download the [example PowerPoint](https://raw.githubusercontent.com/ai-nuts/pptx2video/main/examples/workflow-demo/story.pptx) and render it:

```bash
pptx2video render story.pptx demo-output --resolution 1080p --qa-mode strict
```

Open **`demo-output/video.mp4`**. The bundle also includes **`video.pptx`**, the editable source for your next revision. Choose a **new output directory** for each render. See [demo reproduction](examples/workflow-demo/#reproduce-the-two-renders) for the exact voice, fonts, and settings.

### Edit and render again

Open `demo-output/video.pptx` in PowerPoint. Update a slide, revise the narration in Notes, or change a supported effect in the Animation Pane. Save and rerender:

```bash
pptx2video render demo-output/video.pptx demo-output-v2 --resolution 1080p --qa-mode strict
```

### Use with an agent

Install the skill for a supporting agent such as Claude Code or Codex:

```bash
npx skills add ai-nuts/pptx2video --skill pptx2video
```

Then ask your agent to use **pptx2video** to render a local deck. In hosts that support slash-command invocation:

```text
/pptx2video /absolute/path/to/your-slides.pptx
```

The skill runs the same CLI. It requires the runtime and native dependencies above; installing the skill alone does not install them.

## Author narration in PowerPoint

For each narrated top-level shape or group, add a unique handle and narration block to its **Alt Text**, with a matching block in the slide's **Speaker Notes**:

```text
## [result-card] Main result
Here is our key finding. [[Spotlight] This is the detail to remember.]
```

- **`result-card`** links the narration to the object. The optional heading label is not spoken.
- **Notes** contain the narration blocks. On later edits, the renderer reconciles changes made in Notes or Alt Text.
- **Animation Pane** controls supported entrance effects, order, duration, delay, and grouping. Each narrated entrance completes before that block is spoken.
- **`Spotlight`** keeps the marked words in the narration and captions, and uses their speech timings to focus attention.

Group related shapes when they should animate as one target. For an existing animated deck, the [bootstrap command](skills/pptx2video/references/editable_pptx.md#one-time-bootstrap) can attach a narration script and assign the handles for you.

See the [authoring reference](skills/pptx2video/references/editable_pptx.md) for the complete format, Notes/Alt Text reconciliation, and animation-order conflicts.

## What you get

```text
demo-output/
├── video.mp4                    # Narrated video with burned-in captions
├── video_no_subtitles.mp4       # Video without the caption band
├── video.pptx                   # Editable source for your next iteration
├── manifest.json
└── assets/
    ├── audio/                  # Narration and word timings
    ├── captions/               # Subtitle files
    └── meta/
        ├── timeline.json
        └── reports/            # Source, animation, subtitle, and QA reports
```

The CLI runs QA by default. `--qa-mode warn-only` blocks on errors and reports warnings; **`--qa-mode strict`** also blocks on non-exempt warnings. Reports include `video_qa_report.json` and `subtitle_timing_alignment.json` under `assets/meta/reports/`.

## Useful options

| Need | Option |
| --- | --- |
| Choose a voice and pace | `--voice en-US-AndrewNeural --rate=+5%` |
| Change video size | `--resolution 720p`, `1080p`, `1440p`, or `4k` |
| Follow animated objects | `--animation-pointer cursor` or `laser` |
| Choose Spotlight appearance | `--highlight-style spotlight` or `spotlight_laser` |
| Regenerate narration for changed elements | `--baseline-pptx previous.pptx --narration-mode regenerate` |

Narration regeneration is optional and requires the `regenerate` Python extra plus an OpenAI API key. Ordinary renders keep your authored narration. Matching speech blocks are cached for reuse across renders.

## Compatibility

- **PowerPoint rendering:** LibreOffice renders the slides. Font availability and PowerPoint features can affect visual fidelity.
- **Animations:** The [support matrix](skills/pptx2video/references/animations.md#support-matrix) covers 22 recognized entrance presets, including approximations for complex effects. Unmapped entrance presets can fall back to Fade with a diagnostic. Exit effects and motion paths are outside the supported contract.
- **Narration:** Use structured Notes/Alt Text or bootstrap a deck with a script. The CLI does not automatically write a talk from arbitrary presenter notes.

## Documentation and contributing

- [Agent skill](skills/pptx2video/SKILL.md)
- [CLI and installation](skills/pptx2video/references/cli.md) · [macOS setup](skills/pptx2video/references/macos.md)
- [Editable PPTX guide](skills/pptx2video/references/editable_pptx.md) · [Animation support](skills/pptx2video/references/animations.md)
- [Demo source and reproduction](examples/workflow-demo/)

Issues and pull requests are welcome. For rendering issues, include your OS, `pptx2video --version`, `pptx2video doctor --svg` output, the relevant QA finding, and a minimal PPTX you can share.

Demo GIFs and videos are hosted in [ai-nuts/Storage][demo-storage]. They are loaded when you view them, and are not bundled with this repository or the Python distribution.

## License

[MIT](LICENSE). Part of the [ResearchStudio](https://github.com/microsoft/ResearchStudio) ecosystem; also available as a standalone tool.

[demo-gif]: https://raw.githubusercontent.com/ai-nuts/Storage/2c4a4ed4a067817b0261d7bd52b9ae6c7edda9c7/ResearchStudio/pptx2video/2026-09-15/workflow-demo.gif
[demo-mp4]: https://raw.githubusercontent.com/ai-nuts/Storage/2c4a4ed4a067817b0261d7bd52b9ae6c7edda9c7/ResearchStudio/pptx2video/2026-09-15/workflow-demo.mp4
[demo-storage]: https://github.com/ai-nuts/Storage/tree/2c4a4ed4a067817b0261d7bd52b9ae6c7edda9c7/ResearchStudio/pptx2video/2026-09-15
