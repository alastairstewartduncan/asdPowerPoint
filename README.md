<p align="center"><img src="docs/banner.png" alt="A.S.D PowerPoint" width="760"></p>

# A.S.D PowerPoint

A Windows and Android presentation app with a familiar ribbon layout, Microsoft PowerPoint (.pptx) support, themes, layouts, shapes, tables, charts, transitions, animations, a full slide show with presenter view, printing and a built-in AI assistant. It's the companion to [A.S.D Wordprocessing](https://github.com/alastairstewartduncan/asdwordprocessing) and [A.S.D Excel](https://github.com/alastairstewartduncan/asd-Excel) and shares their look, settings and AI providers.

<p align="center"><img src="docs/screenshot.jpg" alt="Editing a slide" width="760"></p>

## Features

**Slides and editing**
- Ribbon with Home, Insert, Design, Transitions, Animations, Slide Show, Review, View and AI tabs, plus Shape, Picture, Table and Chart tabs when one is selected. Quick access toolbar, File backstage and a status bar with zoom.
- Normal view (slide thumbnails, slide and speaker notes), Slide Sorter and Outline view.
- Ten slide layouts (Title, Title and Content, Section Header, Two Content, Comparison, Title Only, Blank, Content with Caption, Quote, Big Number) with "Click to add" placeholders that pick up the theme.
- New slide (Ctrl+M), duplicate, delete, hide, reset, change layout, drag to reorder, 16:9 and 4:3 slide sizes.
- Click a text box to type: bold, italic, underline, strike, superscript/subscript, fonts from your PC, sizes, colours, highlight, bullets and numbering with indent levels, alignment, line spacing, vertical alignment and shrink-on-overflow.
- Move, resize and rotate anything with the mouse, snap to smart guides, nudge with the arrow keys, align and distribute, bring forward/send back, select several with a marquee, group and ungroup (Ctrl+G / Ctrl+Shift+G), flip, format painter, selection pane.
- Copy and paste within the app and with other apps (text, pictures).
- Find and replace across the presentation. Undo and redo for everything (Ctrl+Z / Ctrl+Y).

**Insert** — 37 shapes (rectangles, ovals, arrows, stars, callouts, flowchart shapes, lines and arrows), text boxes, pictures from your PC (crop, rounded corners, border), tables with header row and banded rows, column/bar/line/area/pie/doughnut charts with an editable data sheet, icons, WordArt-style text, symbols, links to web pages or other slides, slide numbers and the date. Video and audio files up to 50 MB, which can start by themselves, loop or play muted. Solid and gradient fills.

**Design** — 12 themes, each with colour variants, theme colours and fonts throughout, background colours, gradients and pictures, and the option to hide a theme's background graphics, and Design Ideas from the AI.

**Transitions and animations** — Fade, Push, Wipe, Cover, Uncover, Split, Reveal, Zoom, Flip and Morph transitions with direction, duration and auto-advance timing. Entrance animations (Appear, Fade, Fly in, Float in, Zoom, Wipe, Split) on click, with the previous or after the previous, with duration and delay, and text a paragraph at a time. Emphasis (Pulse, Grow, Spin, Teeter) and exit animations too. Preview plays them right on the slide.

**Slide show** (F5)
- Full-screen show from the beginning or current slide, with the keyboard, mouse or clicker. Type a number and Enter to jump, B/W for black/white screen, L for the laser pointer, G for all slides.
- Draw on slides with a pen (Ctrl+P) or highlighter (Ctrl+I), rub out (Ctrl+E), and keep the drawings afterwards if you like. Zoom in on any part of a slide (Z).
- Presenter view (Alt+F5) with the current and next slide, speaker notes (zoomable), timer and clock. With a second screen, the audience sees the slides full screen there.
- Rehearse timings, loop until Esc, hidden slides skipped.

<p align="center"><img src="docs/presenter.jpg" alt="Presenter view" width="760"></p>

**Slide Check** (F7, on the Review tab) — finds text that is hard to read, too small or running out of its box, stretched pictures, objects off the slide or slightly out of line, missing titles and alt text, and too many words or fonts. Fixes most of them with one click, and one undo puts them back. It works offline.

**Files**
- Open: PowerPoint presentations (.pptx, .ppsx, .potx). Drag a file onto the window to open it. Text, formatting, shapes, pictures, tables, charts, backgrounds, theme colours and fonts, groups, gradients, freeform shapes, video and audio, notes, hidden slides, transitions and animations are read in. SmartArt becomes ordinary shapes.
- Files made in other programs are never saved over by AutoSave until you press Save. If a file has something that can't be kept, the app lists it when you open it and offers to save a copy instead of replacing the original.
- Save and export: PowerPoint (.pptx), PDF, a stand-alone web page (.html) and slides as PNG or JPEG pictures. Presentations made here open in Microsoft PowerPoint, Google Slides and LibreOffice, and come back exactly as they were.
- Print slides, notes pages or handouts (3 or 6 to a page) with a live preview.

**AI assistant** (Ctrl+Shift+A)
- Create a whole presentation from a prompt, add slides about a topic, improve or shorten the current slide, write speaker notes for one or every slide, proofread, summarise, translate and get design ideas. Results go straight into the presentation with one click.
- The same choice of AI services as the other A.S.D apps: Claude, OpenAI, Google Gemini and Gemma, OpenRouter (many free models), Groq, Mistral, DeepSeek, xAI, any OpenAI-compatible service, or fully offline with [Ollama](https://ollama.com) or [LM Studio](https://lmstudio.ai). Keys are stored encrypted with Windows data protection.

**Templates** — pitch deck, project update, training session, lesson and quarterly report, plus a blank deck in every theme.

**Safety and speed** — AutoSave (for presentations saved as .pptx), crash recovery and version history (a snapshot on every save, last 50 kept, fewer for presentations with big videos), command palette (Ctrl+Shift+P), dark mode, automatic updates.

**On Android phones and tablets**
- The same editor, files, themes, slide shows and AI assistant, laid out for touch: a quick bar with the tools for whatever is selected, and every ribbon tab under **Tools**.
- Tap to select, tap again to type, drag a selected object to move it, press and hold for the menu, pinch to zoom, and swipe to change slide.
- Opens and saves presentations anywhere Android's file picker reaches, such as the phone, Google Drive or OneDrive. Open .pptx files straight from other apps, and share yours as .pptx.
- Slide shows with swipes and taps, a laser pointer that follows your finger, and presenter view.

<p align="center"><img src="docs/android.jpg" alt="The Android app: editing, tools and AI assistant" width="760"></p>

## Install

### Windows

Download the latest installer (`ASD-PowerPoint-Setup-x.y.z.exe`) or the portable `.exe` from the **Actions** tab (latest "Build Windows app" run ▸ Artifacts) or from **Releases**.

The installer isn't code-signed yet, so Windows SmartScreen may warn you the first time. Choose **More info ▸ Run anyway**.

### Android

Needs Android 8 or later. Download the `.apk` from **Releases**, or from the **Actions** tab (latest "Build Android app" run ▸ Artifacts, which is a zip with the `.apk` inside). Open it on the phone and allow your browser or file app to install unknown apps when Android asks.

A file ending in `-Android-test.apk` is signed with a temporary key, so Android won't install the next version over it: save your presentations outside the app and uninstall it first. See [Signing the Android app](#signing-the-android-app) to avoid that.

## Set up the AI assistant

Open **AI ▸ AI Settings** (or click the provider name at the top of the AI pane) and pick a provider.

| Free options | How |
|---|---|
| Google Gemini and Gemma | Free key from [Google AI Studio](https://aistudio.google.com/apikey), no card needed. |
| OpenRouter | Free account and key from [openrouter.ai](https://openrouter.ai/keys). Tick **Free models only** and press **Load models**. |
| Groq, Mistral | Free tiers; get a key from their consoles. |
| Ollama | Install [Ollama](https://ollama.com), then choose a model under **Download a free model**. Runs offline. |
| LM Studio | Load a model and start the local server, then press **Load models**. Runs offline. |

Paid: Claude ([console.anthropic.com](https://console.anthropic.com)), OpenAI ([platform.openai.com](https://platform.openai.com/api-keys)), DeepSeek, xAI. Press **Load models** to see every model your key can use, or type any model name.

On Android, Ollama and LM Studio run on a computer on the same network: enter that computer's address in AI Settings. Keys are encrypted with a key held in the Android Keystore.

The AI sees the text of your slides and notes only when you ask it something.

## Updates

The installed app checks GitHub releases when it starts and every few hours, downloads new versions in the background and offers **Restart to update**. You can also use **View ▸ Check for Updates**. The portable app tells you when a new version is out and links to the download, and so does the Android app.

## Develop

Requires Node.js 22+.

```bash
npm install
npm run dev          # build and launch the app
npm test             # unit tests (pptx round trips and reading other apps' files)
npm run test:e2e     # launches the app and exercises the UI (Linux needs xvfb-run)
npm run test:mobile  # exercises the Android app's page with touch, at phone and tablet size
npm run android:apk  # build the Android app (needs Node.js 24, Java 21, the Android SDK and the signing settings below)
npm run dist         # build the Windows installer into release/ (run on Windows)
```

To publish a new version, bump `version` in `package.json`, then create a release on GitHub (Releases ▸ Draft a new release, with a new tag such as `v0.2.0`). The workflows build the installer, portable app and Android app and attach them to the release.

### Signing the Android app

Android only installs an update over an app signed with the same key. Make a key once and keep it safe (the key made for A.S.D Wordprocessing works here too):

```bash
keytool -genkeypair -v -keystore asd-release.jks -alias asd -keyalg RSA -keysize 4096 -validity 10000
base64 -w0 asd-release.jks    # the value for the first secret
```

Then add two secrets under the repository's Settings ▸ Secrets and variables ▸ Actions: `ANDROID_KEYSTORE_BASE64` and `ANDROID_KEYSTORE_PASSWORD`. Never commit the key itself.

Project layout:

| Path | What's there |
| --- | --- |
| `src/main` | Electron main process: windows (including the audience screen), file dialogs, printing/PDF, picture export, settings, AI calls, updates |
| `src/preload` | The safe bridge between the page and the main process |
| `src/renderer` | Presentation model, themes, layouts, shapes, slide rendering, undo/redo operations and commands |
| `src/renderer/editor` | The slide canvas (selection, move, resize, rotate, guides) and text editing |
| `src/renderer/io` | PowerPoint (.pptx) reading and writing, and the web page export |
| `src/renderer/features` | Slide show and presenter view, Slide Check, templates, updates |
| `src/renderer/ui`, `panels` | Ribbon, backstage, slide thumbnails, sorter, outline, notes, AI pane |
| `src/mobile` | What the Android app does in place of the Electron main process, and its touch layout |
| `android` | The Android project (Capacitor) and its native plugin: files, printing, sharing, network, key storage |
| `test` | Unit tests and the end-to-end tests for Windows and Android |

## Known limitations

- Old `.ppt` files (PowerPoint 97–2003) need saving as `.pptx` in PowerPoint first.
- Slide masters and custom layouts from PowerPoint are drawn onto the slides rather than kept as masters, so a file saved here loses them.
- Not kept when saving: comments, sections, custom shows, macros, motion paths, merged table cells, embedded Excel sheets and online videos. SmartArt becomes shapes, and equations, ink and 3D models become pictures. The app says so before you save over such a file.
- Scatter, bubble, radar, stock, waterfall, funnel and map charts aren't supported, and combination charts keep only their first kind of series.
- Which videos play depends on the device; MP4 (H.264) is the safest choice.
- Charts made in PowerPoint are read in with their data; their detailed formatting is replaced by the theme's chart style.
- On Android, exported PDFs and printed pages are pictures of the slides, so their text can't be selected. Fonts the phone doesn't have (such as Calibri) are shown with a substitute but kept in the file. There's no second-screen audience view.

PowerPoint is a trademark of Microsoft Corporation. This project is not affiliated with Microsoft.
