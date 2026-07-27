# Recording video in the browser — slide deck

A 40-slide technical deck covering browser video capture for web (specifically Angular)
applications: `getUserMedia`, `MediaRecorder`, codecs and containers, the arithmetic that
determines file size, recommended configurations, and chunked upload to a backend.

- **Deck:** `recording-video-in-the-browser.pptx`
- **Generator:** `build_video_recording_deck.py`

The `.pptx` is generated, not hand-edited. Change the script and rebuild so the two stay in sync.

## Contents

| Section | Topics |
| --- | --- |
| 1. The pipeline | capture → encode → package → deliver; stream sources |
| 2. Capture | `getUserMedia` flow, constraints (`ideal`/`exact`/`min`/`max`), resolution, frame rate |
| 3. Encode & package | codec vs container, MIME type probing, VP8/VP9/H.264/AV1 |
| 4. MediaRecorder | states, events, every constructor option |
| 5. Sizing the file | bitrate, bits per pixel per frame, worked calculation, reference ladder |
| 6. Configuration | standard, performance-first, and detail-critical configs |
| 7. Delivery | chunk assembly, why chunks are not standalone files, upload protocol |
| 8. Gotchas | browser and Angular pitfalls, cheat sheet |

Every slide carries speaker notes with the background a presenter needs.

## Rebuilding

```bash
pip install python-pptx
python3 docs/build_video_recording_deck.py docs/recording-video-in-the-browser.pptx
```

## Previewing without PowerPoint

```bash
soffice --headless --convert-to pdf --outdir /tmp/render docs/recording-video-in-the-browser.pptx
pdftoppm -png -r 110 /tmp/render/recording-video-in-the-browser.pdf /tmp/render/slide
```

The deck uses Calibri for text and Consolas for code. Both ship with Microsoft Office; on
Linux, LibreOffice substitutes metrically similar fonts. Code blocks use exact point line
spacing and auto-shrink to fit their panel, so layout holds up under font substitution.
