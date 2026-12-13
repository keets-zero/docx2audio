# docx2audio

Turn any document into an audiobook for personal listening — one MP3 per chapter, using Microsoft's neural voices via [edge-tts](https://github.com/rany2/edge-tts). Free, no API key, no account. Runs locally; internet is only needed while the audio is generated.

Built because I wanted to listen to my own self-published books during commutes, and every existing option either sounded robotic or charged per word. It has since grown into a general "make audio of my notes" tool.

![docx2audio](docx2audio-1.png)

**[Download the Windows exe](https://github.com/keets-zero/docx2audio/releases/latest)** — no Python or installation needed, just double-click.

## Features

- **Three-step GUI** anyone can use: pick a document, pick a voice, press create. Progress bar, plain-language status, and an "open folder" button when done. Interface in Swedish or English (toggle in the top-right corner).
- **Reads .docx, .md and .txt.** Word documents split into one MP3 per chapter on heading styles; Markdown splits on `#` headings; plain text becomes a single file.
- **Handles documents without headings.** If no Heading 1 exists it tries Heading 2, then 3; a document with no headings at all becomes one audio file named after the document. Notes just work.
- **Skips what makes bad listening.** Code blocks (detected via background shading or monospace fonts in Word, ``` fences in Markdown) are replaced with a short spoken marker instead of being spelled out character by character. Tables are skipped by default. Figure captions are rewritten. Markdown list markers, links and formatting are cleaned away.
- **Friendly voice picker.** Voices appear as "Svenska – Sofie (kvinna)" or "English, GB – Ryan (male)", not as locale codes. 300+ voices in 70+ languages, with a built-in offline fallback list if the online catalogue can't be fetched.

  ![Voice picker](docx2audio-2.png)
- **Audiobook-ready output.** The MP3s land in a new folder next to your document, named `<document>_ljudbok` (changeable under Advanced) — the GUI's "open folder" button takes you straight there. Files are numbered `01 - Chapter title.mp3`, `02 - …` and ID3-tagged (album, title, track, author) so audiobook players sort chapters correctly and remember your position.
- **Advanced options** (collapsed by default): output folder, speech rate, skip chapters/sections by name, author tag, read tables aloud.

## Install and run (from source)

Requires Python 3.10+.

```
pip install -r requirements.txt
python gui.py
```

Prefer the command line? The core is a full CLI:

```
python docx2audio.py mybook.docx --dry-run          # preview the chapter split
python docx2audio.py mybook.docx -v sv-SE-SofieNeural -r +10% --skip-sections "Quiz"
python docx2audio.py --list-voices en               # list voices per language
```

## Build a standalone .exe (Windows)

A prebuilt exe is available under [Releases](https://github.com/keets-zero/docx2audio/releases/latest). To build it yourself:

```
python -m pip install pyinstaller
powershell -ExecutionPolicy Bypass -File .\build.ps1
```

`build.ps1` produces a single self-contained `docx2audio.exe` in the project folder and cleans up all build artifacts. The exe needs nothing installed on the target machine — send just the one file to anyone. It always uses `python -m PyInstaller`, so it builds against the same Python environment that runs the app (important if you have multiple Python versions installed).

Note: unsigned PyInstaller executables can trigger Windows SmartScreen on first launch ("Windows protected your PC") — choose *More info → Run anyway*.

## Listening on your phone

Copy the output folder to your phone and open it in an audiobook player such as Smart AudioBook Player or Voice (Android). The numbering and ID3 tags make the chapters show up as a proper book with resume support.

## How it decides what to read

| Content | What happens |
|---|---|
| Heading at split level | Starts a new MP3, title spoken first |
| Sub-headings | Spoken as section titles |
| Body text | Read as-is |
| Code blocks / ``` fences | One spoken marker per block ("Code example – see the book.") |
| Tables | Skipped (optional: read aloud) |
| Figure captions | "Figure: …" |
| Images | Ignored (no text to read) |
| URLs | Replaced with "web address in the book" |
| Chapters named in *skip chapters* | Not generated at all |

## Notes

- **Personal use only for the generated audio.** edge-tts uses Microsoft Edge's online TTS service unofficially — there is no license granting commercial rights to the voices. Listening to your own books and notes is fine; **selling or commercially distributing the generated audio (e.g. as audiobooks) is not.** If you need commercial rights, use Microsoft's official Azure Speech service (same voices, paid, properly licensed) — the core of this tool could be adapted to call it.
- edge-tts is free and widely used, but not an SLA — if generation fails mid-book, rerun; finished chapters are simply overwritten.
- A ~37,000-word book becomes roughly 4 hours of audio, generated far faster than real time.
- Time estimates assume ~150 spoken words per minute.

## License

MIT
