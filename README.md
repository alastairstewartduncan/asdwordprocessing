<p align="center"><img src="docs/banner.png" alt="A.S.D Wordprocessing" width="760"></p>

# A.S.D Wordprocessing

A Windows word processor with a familiar ribbon layout, Microsoft Word (.docx) support, letter templates, mail merge, track changes, comments and a built-in AI writing assistant.

## Features

**Writing and formatting**
- Ribbon with Home, Insert, Design, Layout, References, Mailings, Review, View and AI tabs, a quick access toolbar, a File backstage and a status bar with word count and zoom.
- Fonts from your PC, sizes, bold/italic/underline/strike, subscript/superscript, text colour and highlight, Format Painter.
- Real pages on screen: text flows from page to page as you type, with headers, footers and page numbers where they will print.
- Styles gallery (Normal, Title, Subtitle, Headings 1–4, Quote, Code), bullets and numbering, alignment, and paragraph indents, spacing, line spacing, shading and "start on a new page".
- Tab and Shift+Tab, small caps and all caps.
- Document styles (Classic, Modern, Professional, Elegant, Clean, Typewriter) that set fonts and heading colours.
- Tables (insert grid, add/delete rows and columns, merge/split, header row), pictures (resizable), links, symbols, dates, horizontal lines.
- Page setup: A4, Letter, Legal, A5, portrait/landscape, margin presets, one to three columns, page breaks.
- Headers and footers with page numbers (`{PAGE}` and `{PAGES}`) and an optional different first page.
- Equations, with buttons for the common pieces and a live preview (Alt+=). They're saved as real Word equations.
- Charts (column, bar, line, area, pie, doughnut) from typed data, a table in the document or cells pasted from Excel. They're saved as real Word charts with their data.
- Shapes with text and colours, and text wrapped round pictures, charts and shapes.
- A picture or logo in the header or footer, on the left, centre or right.
- Footnotes, and a table of contents with page numbers that keeps itself up to date.

**Files**
- Open: Word (.docx, plus .dotx templates and .docm, which open as a new document), OpenDocument (.odt), Rich Text (.rtf), HTML, Markdown, plain text and CSV (as a table). Drag a file onto the window to open it.
- Save and export: Word (.docx, the default), Word template (.dotx), PDF, OpenDocument (.odt), Rich Text (.rtf), HTML, Markdown, plain text and EPUB e-book.
- Print with your page size, orientation and margins.
- Opening a Word file keeps its fonts, sizes, colours, styles, spacing, lists, tables, headers and footers, footnotes, **comments and tracked changes**.
- If a Word file contains something the app can't keep, it tells you and offers to save a copy before it touches your original. AutoSave waits until you've chosen.
- Word exports keep headings, lists, tables, images, links, fonts, colours, page setup, headers/footers, **comments and tracked changes**.

**Review**
- Track changes (insertions and deletions with author and time), accept/reject one or all, previous/next change.
- Comments pane with edit and resolve.
- UK English spellcheck with right-click suggestions.
- Editor (F7): a free, offline check for grammar slips, wordiness and accessibility. No AI key or internet needed.
- Word count with Flesch reading ease and grade level.

**AI assistant** (Ctrl+Shift+A)
- Improve writing, fix spelling and grammar, shorter/longer, more formal/friendly, plain English, summarise, continue writing, change tone, translate.
- Turn bullet points or notes into a letter, or draft anything from a prompt.
- Grammar & style checker that explains each suggestion, and an AI thesaurus (Shift+F7).
- Choose from many AI services: Claude, OpenAI, Google Gemini and Gemma, OpenRouter (hundreds of models, many free), Groq, Mistral, DeepSeek, xAI, any OpenAI-compatible service, or fully offline with [Ollama](https://ollama.com) or [LM Studio](https://lmstudio.ai). Keys are stored encrypted with Windows data protection.

**Templates and mail merge**
- Formal, business, cover, complaint and resignation letters, memo, invoice, report and CV templates.
- Mail merge: load recipients from CSV or Excel (.xlsx), insert `{{Field}}` placeholders, preview each record and merge into one Word document.

**Safety and speed**
- AutoSave (for documents already saved as .docx, .odt or .html), crash recovery and version history (a snapshot on every save, last 50 kept).
- Command palette (Ctrl+Shift+P), Navigation pane with search and headings (Ctrl+F), Find & Replace (Ctrl+H), focus mode (Ctrl+Shift+F), dark mode, full screen.

## Install

Download the latest installer (`ASD-Wordprocessing-Setup-x.y.z.exe`) or the portable `.exe` from the **Actions** tab (latest "Build Windows app" run ▸ Artifacts) or from **Releases**.

The installer isn't code-signed yet, so Windows SmartScreen may warn you the first time. Choose **More info ▸ Run anyway**.

### Android phones and tablets

Each release also has `ASD-Wordprocessing-x.y.z-Android.apk`. Open the release page on the phone, download the `.apk` and open it. Android asks once to allow installs from your browser or Files app; allow it, then tap **Install**.

The phone app is the same editor with a **Mobile view** (text wraps to the screen; tap it in the bottom bar to switch to **Print Layout**). Files open and save through Android's file picker, so Save writes back to the same file in Downloads, Drive or wherever it came from. The share button sends the document by email, WhatsApp, Drive and so on. Print uses Android's print screen, which also has **Save as PDF**. Documents can be opened straight from Files or an email attachment with **Open with ▸ A.S.D Wordprocessing**. The app tells you when a newer version is on GitHub.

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

## Updates

The installed app checks GitHub releases when it starts and every few hours, downloads new versions in the background and offers **Restart to update**. You can also use **View ▸ Check for Updates** or **About ▸ Check for updates**. The portable app tells you when a new version is out and links to the download.

## Develop

Requires Node.js 22+.

```bash
npm install
npm run dev          # build and launch the app
npm test             # unit tests (exports, RTF/CSV import, mail merge, readability)
npm run test:e2e     # launches the app and exercises the UI (Linux needs xvfb-run)
npm run dist         # build the Windows installer into release/ (run on Windows)
npm run build:android  # build the phone version and copy it into android/ (Node.js 24+)
```

The Android app (`android/`, Capacitor) is built by `.github/workflows/android.yml`. Release builds are signed with the key in the `ANDROID_KEYSTORE_BASE64` and `ANDROID_KEYSTORE_PASSWORD` repository secrets; without them the workflow makes a test build. Every release must use the same key, or phones won't install the update.

To publish a new version, bump `version` in `package.json`, then create a release on GitHub (Releases ▸ Draft a new release, with a new tag such as `v0.2.0`). The workflow builds the installer and portable app and attaches them to the release.

Project layout:

| Path | What's there |
| --- | --- |
| `src/main` | Electron main process: window, file dialogs, printing/PDF, settings, AI calls |
| `src/preload` | The safe bridge between the page and the main process |
| `src/renderer` | The app UI: ribbon, editor, panes, dialogs |
| `src/renderer/editor` | TipTap editor setup, page breaks, TOC, comments, track changes, search |
| `src/renderer/io` | Importers (.docx, .odt, .rtf, .csv…) and exporters (.docx, .dotx, .odt, .rtf, .html, .md, .epub) |
| `src/mobile` | The Android version of the bridge (files, print, share, AI over Android networking) and phone layout |
| `android` | The Android project, including the app's native plugin (`AsdNativePlugin.java`) |
| `test` | Unit tests and the end-to-end tests |

## Known limitations

- Opening .docx doesn't keep SmartArt, grouped or unusual shapes, scatter and stock charts, the exact position of floating objects, or different page layouts within one document. The app lists what is missing before you save over the original.
- Charts, shapes and equations open from Word files in the app's own style, so some detailed styling is lost.
- OpenDocument and Rich Text files hold charts and shapes as pictures, and Rich Text holds equations as text. Opening these formats loses some formatting, so the app asks before saving over the original.
- Footnotes show at the end of the document on screen, in print and in PDF. In Word, OpenDocument and Rich Text files they sit at the bottom of the page.
- In a document with two or three columns, a page break moves to the next column on screen.
- Page view needs an up-to-date Android System WebView on phones; older ones show one long page.
- Old `.doc` files need converting to `.docx` first.

Word is a trademark of Microsoft Corporation. This project is not affiliated with Microsoft.
