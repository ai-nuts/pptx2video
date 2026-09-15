# PPTX → video → edit → render again

[Watch the 60-second GIF](https://raw.githubusercontent.com/ai-nuts/Storage/2c4a4ed4a067817b0261d7bd52b9ae6c7edda9c7/ResearchStudio/pptx2video/2026-09-15/workflow-demo.gif) · [Watch with sound](https://raw.githubusercontent.com/ai-nuts/Storage/2c4a4ed4a067817b0261d7bd52b9ae6c7edda9c7/ResearchStudio/pptx2video/2026-09-15/workflow-demo.mp4)

The demo makes **pptx2video** the explicit conversion step: an editable PPTX
is passed to the open-source skill, which produces the narrated MP4 and an
editable `video.pptx`. After editing the source, the skill is invoked again.
Two smoothly expanded invocation panels show `/pptx2video story.pptx` and
`/pptx2video story-edited.pptx`, the repository name and installation command,
the rendering stages, and the returned files.

The demo also shows source and result side by side. On the left is a
PowerPoint-style editor reconstructed in code, with a ribbon, slide thumbnail,
canvas, Notes, and Animation Pane. A cursor selects the third card, selects
and replaces its text, opens the fill palette, chooses a new color, changes
Zoom to Wipe, edits its duration from 0.35 to 0.30 seconds, and updates Notes.
The cursor then swaps the positions of cards 02 and 03, reorders the
Animation Pane and Notes to 01 → 03 → 02, and saves the file. The outer composition uses a
beige background. The PPTX retains its original near-white canvas and the
editor retains standard white/light-gray chrome. Both the editor and video
output are raised panels with rounded corners, fine borders, and soft shadows.
On the right is video produced by the public pptx2video CLI from the matching
PPTX. The swapped positions, new playback order, text, color, narration, and
faster native entrance effect appear in the second render.

- [Original PPTX](story.pptx)
- [Edited PPTX](story-edited.pptx)
- [Original rendered MP4](https://raw.githubusercontent.com/ai-nuts/Storage/2c4a4ed4a067817b0261d7bd52b9ae6c7edda9c7/ResearchStudio/pptx2video/2026-09-15/original.mp4) · [Edited rendered MP4](https://raw.githubusercontent.com/ai-nuts/Storage/2c4a4ed4a067817b0261d7bd52b9ae6c7edda9c7/ResearchStudio/pptx2video/2026-09-15/edited.mp4)
- [Returned editable PPTX](renders/original.pptx) · [Returned PPTX after edits](renders/edited.pptx)
- [Composition evidence](workflow-evidence.json)
- [Original-render QA](reports/original/video_qa_report.json) · [Edited-render QA](reports/edited/video_qa_report.json)

The editor is a stylized reconstruction informed by a reference screenshot;
none of the screenshot's pixels are included. Its canvas uses previews of the
real PPTX files. The cursor, selection, typing, palette, and control changes
are an illustrated editing sequence. The right-hand videos are actual
renders, played at their original speed after their initial black/silent
padding is removed equally from picture and audio. This is not a screen recording or a
measurement of conversion speed. The skill-call panel is also an illustrated,
condensed workflow, not a recording of an agent session. Its returned files
and QA status correspond to the verified CLI render bundles. “Editable”
refers to the retained PPTX source: edits are reflected by rerendering the
MP4, not by editing the encoded MP4 directly.

The GIF and MP4 files are hosted in [ai-nuts/Storage](https://github.com/ai-nuts/Storage/tree/2c4a4ed4a067817b0261d7bd52b9ae6c7edda9c7/ResearchStudio/pptx2video/2026-09-15). Cloning this repository does not download them. The small editable PPTX files and scripts remain here.

## Reproduce the two renders

Install the [CLI and native dependencies](../../README.md#use-without-an-llm), plus
Inter for the source deck's typography. Then run from this directory, using
fresh output directories:

```bash
pptx2video render story.pptx render-original \
  --resolution 1080p --voice en-US-AndrewNeural --rate=+10% --qa-mode strict

pptx2video render story-edited.pptx render-edited \
  --baseline-pptx story.pptx \
  --resolution 1080p --voice en-US-AndrewNeural --rate=+10% --qa-mode strict
```

Each bundle contains the narrated video, captions, editable PowerPoint,
timeline, and strict QA reports. Both source renders used for the published
demo passed with zero errors and warnings and word-aligned subtitles.

## Rebuild the workflow GIF

```bash
python compose_workflow.py render-original render-edited workflow-output
```

The compositor was validated on Linux and requires FFmpeg, FFprobe,
LibreOffice, Poppler, Fontconfig, Inter, DejaVu Sans Mono, and Pillow. It checks
both render reports, composes a 60-second MP4, creates a looping 1280-pixel GIF,
and verifies its duration. The complete source clips must each fit in their
10-second playback windows. The output evidence records the original-video
hashes, PPTX hashes, scene times, final artifact hashes, and verifies that the
third target really changed from Zoom / 0.35 s to Wipe / 0.30 s. The GIF is
1280 pixels wide, 20 fps, 60 seconds, and loops continuously.

The editor and player remain the same windows throughout each transition.
They move and scale with quintic easing while the central skill node expands
and collapses. Headings fade sequentially so old and new text do not overlap.
The actual first slide frame is placed in the player before playback starts,
preventing a black-frame interruption. The MP4 renders the motion at 30 fps.

The walkthrough proceeds through these scenes:

| Time | Process |
| --- | --- |
| 0–3 s | PPTX and output, with pptx2video explicitly identified as the renderer |
| 2.2–10 s | Windows smoothly make room for the expanded skill panel; invoke `/pptx2video story.pptx`, then collapse the panel into playback |
| 10–20 s | Actual first render plays alongside its source slide |
| 20–33.6 s | Selection, typing, fill, effect, duration, and Notes edits |
| 33.6–35.2 s | Swap card 03 into the middle and card 02 to the right |
| 35.2–37 s | Reorder the Animation Pane and save the edited PPTX |
| 36.6–44 s | Smoothly expand the same skill panel, invoke it with `story-edited.pptx`, and return to the same player |
| 44–54 s | Actual second render shows the new positions and playback order |
| 54–60 s | Edit the PPTX, rerender with pptx2video; repository link |

## Regenerate the PowerPoints

```bash
python build_deck.py
python edit_deck.py
```

These commands rewrite the two example PPTX files. All slide text, shapes, and
native animations are editable; there are no stock photos or flattened slides
in either source deck. Save manual edits elsewhere before rebuilding.
