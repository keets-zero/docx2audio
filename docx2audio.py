#!/usr/bin/env python3
"""
docx2audio — turn any .docx into an audiobook, one MP3 per chapter.

Uses Microsoft's neural voices via edge-tts (free, no API key; requires
internet during generation). Splits on Heading 1 by default, skips code
blocks and tables (they make terrible listening), tags every MP3 so
audiobook players sort chapters correctly.

    pip install python-docx edge-tts mutagen
    python docx2audio.py mybook.docx --dry-run
    python docx2audio.py mybook.docx -v en-US-AriaNeural

List available voices for your language:
    python docx2audio.py --list-voices sv
"""

from __future__ import annotations

import argparse
import asyncio
import re
import sys
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path

# Fonts that mark a run as "code" when a whole paragraph uses them.
MONO_FONTS = {
    "consolas", "courier new", "courier", "cascadia code", "cascadia mono",
    "fira code", "jetbrains mono", "source code pro", "menlo", "monaco",
    "dejavu sans mono", "lucida console", "roboto mono", "ubuntu mono",
}

WORDS_PER_MINUTE = 150  # rough narration speed, for time estimates


@dataclass
class Options:
    voice: str = "en-US-AriaNeural"
    rate: str = "+0%"
    split_level: int = 1                      # heading level that starts a new file
    skip_chapters: list[str] = field(default_factory=list)   # case-insensitive titles
    skip_sections: list[str] = field(default_factory=list)   # sub-heading titles to skip
    code_marker: str = "Code example - see the book."
    figure_marker: str = "Figure: "
    read_tables: bool = False
    artist: str = ""
    album: str = ""


@dataclass
class Chapter:
    title: str
    text: str

    @property
    def words(self) -> int:
        return len(self.text.split())

    @property
    def minutes(self) -> float:
        return self.words / WORDS_PER_MINUTE


# --------------------------------------------------------------- docx parsing

def _load_docx():
    try:
        from docx import Document
        from docx.oxml.ns import qn
        return Document, qn
    except ImportError:
        sys.exit("Missing dependency. Run:  pip install python-docx edge-tts mutagen")


def _para_shading(par, qn) -> str | None:
    pPr = par._p.pPr
    if pPr is None:
        return None
    shd = pPr.find(qn("w:shd"))
    if shd is None:
        return None
    fill = shd.get(qn("w:fill"))
    return None if fill in (None, "auto", "FFFFFF", "ffffff") else fill


def _is_mono(par) -> bool:
    runs = [r for r in par.runs if r.text.strip()]
    if not runs:
        return False
    for r in runs:
        name = (r.font.name or "").lower()
        if name not in MONO_FONTS:
            return False
    return True


def _heading_level(par) -> int | None:
    s = (getattr(par.style, "name", "") or "").lower()
    m = re.match(r"^(?:heading|rubrik|überschrift|titre|título|otsikko)\s+(\d)$", s)
    return int(m.group(1)) if m else None


def extract_chapters(docx_path: str | Path, opt: Options) -> list[Chapter]:
    """Split a document into chapters at heading level `opt.split_level`.

    Supports .docx, .md (split on # headings, ``` blocks become code markers)
    and .txt (whole file as one chapter).

    Fallbacks for documents without proper heading styles: if no chapters are
    found at the requested level, the next two levels are tried; if the
    document has no headings at all, everything becomes ONE chapter named
    after the file."""
    suffix = Path(docx_path).suffix.lower()
    if suffix in (".md", ".markdown"):
        return _extract_markdown(docx_path, opt)
    if suffix == ".txt":
        text = Path(docx_path).read_text(encoding="utf-8", errors="replace")
        stem = Path(docx_path).stem
        return [Chapter(stem, stem + ".\n\n" + text)] if text.strip() else []
    for level in (opt.split_level, opt.split_level + 1, opt.split_level + 2):
        chapters = _extract_at_level(docx_path, opt, level, forced_title=None)
        if chapters:
            return chapters
    return _extract_at_level(docx_path, opt, split_level=99,
                             forced_title=Path(docx_path).stem)


def _extract_markdown(path: str | Path, opt: Options) -> list[Chapter]:
    lines = Path(path).read_text(encoding="utf-8", errors="replace").splitlines()
    skip_ch = {s.strip().lower() for s in opt.skip_chapters if s.strip()}
    skip_sec = {s.strip().lower() for s in opt.skip_sections if s.strip()}

    # find the split level: shallowest heading depth present
    depths = [len(m.group(1)) for ln in lines
              if (m := re.match(r"^(#{1,6})\s+\S", ln))]
    split = min(depths) if depths else None

    chapters: list[Chapter] = []
    title = None if split else Path(path).stem
    parts = [] if split else [title + ".\n\n"]
    in_fence = False
    fence_announced = False
    skipping_section = False

    def flush():
        nonlocal title, parts
        if title and any(p.strip() for p in parts):
            chapters.append(Chapter(title, "".join(parts)))
        title, parts = None, []

    for ln in lines:
        if re.match(r"^\s*(```|~~~)", ln):
            in_fence = not in_fence
            if in_fence and not fence_announced and title and opt.code_marker \
                    and not skipping_section:
                parts.append(opt.code_marker + "\n\n")
                fence_announced = True
            if not in_fence:
                fence_announced = False
            continue
        if in_fence:
            continue
        m = re.match(r"^(#{1,6})\s+(.*)$", ln)
        if m and split and len(m.group(1)) == split:
            flush()
            title = m.group(2).strip() or "Untitled"
            parts = [title + ".\n\n"]
            skipping_section = False
            continue
        if m and title:
            head = m.group(2).strip()
            skipping_section = head.lower() in skip_sec
            if not skipping_section:
                parts.append("\n\n" + head + ".\n\n")
            continue
        if title is None or skipping_section:
            continue
        text = ln.strip()
        if not text:
            continue
        text = re.sub(r"^[-*+]\s+|\d+\.\s+", "", text)          # list markers
        text = re.sub(r"!\[[^\]]*\]\([^)]*\)", "", text)        # images
        text = re.sub(r"\[([^\]]+)\]\([^)]*\)", r"\1", text)    # links -> text
        text = text.replace("**", "").replace("*", "").replace("`", "")
        if text.strip():
            parts.append(text.strip() + " ")

    flush()
    return [c for c in chapters if c.title.lower().strip() not in skip_ch]


def _extract_at_level(docx_path: str | Path, opt: Options, split_level: int,
                      forced_title: str | None) -> list[Chapter]:
    Document, qn = _load_docx()
    doc = Document(str(docx_path))

    skip_ch = {s.strip().lower() for s in opt.skip_chapters if s.strip()}
    skip_sec = {s.strip().lower() for s in opt.skip_sections if s.strip()}

    chapters: list[Chapter] = []
    title: str | None = forced_title
    parts: list[str] = [forced_title + ".\n\n"] if forced_title else []
    in_code = False
    skipping_section = False

    def flush():
        nonlocal title, parts
        if title and any(p.strip() for p in parts):
            chapters.append(Chapter(title, "".join(parts)))
        title, parts = None, []

    # iterate paragraphs AND tables in document order
    from docx.table import Table
    from docx.text.paragraph import Paragraph as P

    body = doc.element.body
    for child in body.iterchildren():
        if child.tag == qn("w:tbl"):
            if title and opt.read_tables and not skipping_section:
                tbl = Table(child, doc)
                for row in tbl.rows:
                    cells = [c.text.strip() for c in row.cells if c.text.strip()]
                    if cells:
                        parts.append(". ".join(cells) + ".\n")
            continue
        if child.tag != qn("w:p"):
            continue
        par = P(child, doc)
        text = par.text.strip()
        lvl = _heading_level(par)

        if lvl == split_level:
            flush()
            title = text or "Untitled"
            parts = [title + ".\n\n"]
            in_code = skipping_section = False
            continue

        if title is None:
            continue  # front matter before the first split heading

        if lvl is not None and lvl > split_level:
            skipping_section = text.lower() in skip_sec
            if not skipping_section and text:
                parts.append("\n\n" + text + ".\n\n")
            in_code = False
            continue

        if skipping_section:
            continue

        # code: shaded paragraph or fully monospace paragraph
        if _para_shading(par, qn) or _is_mono(par):
            if not in_code and opt.code_marker:
                parts.append(opt.code_marker + "\n\n")
            in_code = True
            continue
        in_code = False

        if not text:
            continue

        m = re.match(r"^(fig(?:ure|ur)?\.?\s*[\d.]*)[:.]?\s*(.*)$", text, re.IGNORECASE)
        if m and m.group(2):
            parts.append(f"{opt.figure_marker}{m.group(2)}\n\n")
            continue

        parts.append(text + " ")

    flush()
    return [c for c in chapters if c.title.lower().strip() not in skip_ch]


# --------------------------------------------------------------- text cleanup

def clean_for_tts(text: str) -> str:
    text = text.replace("`", "").replace("**", "").replace("·", ",")
    text = re.sub(r"https?://\S+", " (web address in the book) ", text)
    text = re.sub(r"[ \t]+", " ", text)
    return text.strip()


def safe_filename(name: str, maxlen: int = 60) -> str:
    n = unicodedata.normalize("NFKD", name)
    n = re.sub(r"[^\w\s-]", "", n, flags=re.UNICODE).strip()
    n = re.sub(r"\s+", " ", n)
    return n[:maxlen] or "chapter"


# ----------------------------------------------------------------- synthesis

CHUNK_CHARS = 1200   # small requests survive Edge TTS's flaky service far better


def split_chunks(text: str, limit: int = CHUNK_CHARS) -> list[str]:
    """Split on paragraphs, then sentences, so each request stays short."""
    pieces: list[str] = []
    for para in re.split(r"\n\s*\n", text):
        para = para.strip()
        if not para:
            continue
        if len(para) <= limit:
            pieces.append(para)
            continue
        for sent in re.split(r"(?<=[.!?:;])\s+", para):
            while len(sent) > limit:               # one very long sentence
                cut = sent.rfind(" ", 0, limit)
                cut = cut if cut > 0 else limit
                pieces.append(sent[:cut]); sent = sent[cut:].lstrip()
            if sent:
                pieces.append(sent)
    chunks: list[str] = []
    for p in pieces:
        if chunks and len(chunks[-1]) + len(p) + 2 <= limit:
            chunks[-1] += "\n\n" + p
        else:
            chunks.append(p)
    return chunks


async def _synth_chunk(text: str, voice: str, rate: str, tries: int,
                       progress) -> bytes:
    import edge_tts
    for attempt in range(1, tries + 1):
        try:
            audio = bytearray()
            comm = edge_tts.Communicate(text, voice, rate=rate)
            async for part in comm.stream():
                if part["type"] == "audio":
                    audio += part["data"]
            if not audio:
                raise RuntimeError("empty audio")
            return bytes(audio)
        except Exception as e:
            if attempt == tries:
                raise RuntimeError(f"Edge TTS gav upp efter {tries} försök: {e}") from e
            wait = min(2 * attempt, 30)
            if attempt % 5 == 0:
                progress(f"    tjänsten nekar, försöker igen ({attempt}/{tries}) ...")
            await asyncio.sleep(wait)


async def synthesize(text: str, voice: str, rate: str, out_path: Path,
                     tries: int = 40, progress=lambda m: None):
    """Edge TTS often drops the connection (close code 1006) - on long texts
    almost always. Send short chunks, retry each one, join the MP3 frames,
    and never leave a half-written file behind."""
    tmp = out_path.with_suffix(".part")
    try:
        with open(tmp, "wb") as f:
            for chunk in split_chunks(text):
                f.write(await _synth_chunk(chunk, voice, rate, tries, progress))
        tmp.replace(out_path)
    finally:
        tmp.unlink(missing_ok=True)


def tag_mp3(path: Path, opt: Options, title: str, track: int, total: int):
    try:
        from mutagen.easyid3 import EasyID3
        from mutagen.id3 import ID3NoHeaderError
        try:
            tags = EasyID3(str(path))
        except ID3NoHeaderError:
            from mutagen.mp3 import MP3
            m = MP3(str(path)); m.add_tags(); m.save()
            tags = EasyID3(str(path))
        if opt.album:
            tags["album"] = opt.album
        if opt.artist:
            tags["artist"] = opt.artist
        tags["title"] = title
        tags["tracknumber"] = f"{track}/{total}"
        tags["genre"] = "Audiobook"
        tags.save()
    except Exception:
        pass  # tags are nice-to-have, never fail the run


def convert(docx_path: str | Path, out_dir: str | Path, opt: Options,
            progress=print, should_stop=lambda: False) -> list[Path]:
    """Full pipeline. `progress(msg)` gets one line per chapter; `should_stop()`
    is polled between chapters so a GUI can cancel cleanly."""
    src = Path(docx_path)
    if not opt.album:
        opt.album = src.stem
    chapters = extract_chapters(src, opt)
    if not chapters:
        raise ValueError("No chapters found - does the document use headings?")

    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)
    written: list[Path] = []
    total = len(chapters)
    for i, ch in enumerate(chapters, 1):
        if should_stop():
            progress("Stopped by user.")
            break
        text = clean_for_tts(ch.text)
        fname = out / f"{i:02d} - {safe_filename(ch.title)}.mp3"
        if fname.exists() and fname.stat().st_size > 0:
            progress(f"[{i:02d}/{total}] {ch.title}  (finns redan, hoppar över)")
            written.append(fname)
            continue
        progress(f"[{i:02d}/{total}] {ch.title}  ({ch.words} words, ~{ch.minutes:.0f} min)")
        asyncio.run(synthesize(text, opt.voice, opt.rate, fname, progress=progress))
        tag_mp3(fname, opt, ch.title, i, total)
        written.append(fname)
    return written


async def list_voices(lang_prefix: str = "") -> list[dict]:
    import edge_tts
    voices = await edge_tts.list_voices()
    p = lang_prefix.lower()
    return [v for v in voices if v["Locale"].lower().startswith(p)]


# ----------------------------------------------------------------------- CLI

def main():
    ap = argparse.ArgumentParser(
        description="Turn a .docx into an audiobook (one MP3 per chapter).")
    ap.add_argument("docx", nargs="?", help="path to the .docx file")
    ap.add_argument("-o", "--out", help="output folder (default: <name>_audiobook)")
    ap.add_argument("-v", "--voice", default="en-US-AriaNeural",
                    help="edge-tts voice (see --list-voices)")
    ap.add_argument("-r", "--rate", default="+0%",
                    help="speech rate, e.g. +10%% or -5%%")
    ap.add_argument("--split-level", type=int, default=1,
                    help="heading level that starts a new file (default 1)")
    ap.add_argument("--skip-chapters", default="",
                    help="comma-separated chapter titles to skip, e.g. 'Index,Answer key'")
    ap.add_argument("--skip-sections", default="",
                    help="comma-separated sub-heading titles to skip, e.g. 'Quiz'")
    ap.add_argument("--code-marker", default="Code example - see the book.",
                    help="spoken replacement for code blocks ('' reads nothing)")
    ap.add_argument("--read-tables", action="store_true",
                    help="read table contents aloud (skipped by default)")
    ap.add_argument("--artist", default="", help="ID3 artist tag (author name)")
    ap.add_argument("--dry-run", action="store_true",
                    help="show the chapter list, generate no audio")
    ap.add_argument("--list-voices", metavar="LANG", nargs="?", const="",
                    help="list voices, optionally filtered by language code (sv, en, de...)")
    args = ap.parse_args()

    if args.list_voices is not None:
        for v in asyncio.run(list_voices(args.list_voices)):
            print(f"  {v['ShortName']:<32} {v['Gender']:<7} {v['Locale']}")
        return

    if not args.docx:
        ap.error("missing .docx path (or use --list-voices)")
    src = Path(args.docx)
    if not src.exists():
        sys.exit(f"File not found: {src}")

    opt = Options(
        voice=args.voice, rate=args.rate, split_level=args.split_level,
        skip_chapters=args.skip_chapters.split(","),
        skip_sections=args.skip_sections.split(","),
        code_marker=args.code_marker, read_tables=args.read_tables,
        artist=args.artist, album=src.stem,
    )

    chapters = extract_chapters(src, opt)
    if not chapters:
        sys.exit("No chapters found - does the document use Heading styles?")

    print(f"Book:     {src.stem}")
    print(f"Voice:    {opt.voice}   Rate: {opt.rate}")
    print(f"Chapters: {len(chapters)}\n")
    if args.dry_run:
        for i, ch in enumerate(chapters, 1):
            print(f"  {i:02d}. {ch.title}  ({ch.words} words, ~{ch.minutes:.0f} min)")
        print("\n(dry run: no audio generated)")
        return

    out_dir = Path(args.out or f"{src.stem}_audiobook")
    convert(src, out_dir, opt)
    print(f"\nDone! MP3 files are in: {out_dir.resolve()}")


if __name__ == "__main__":
    main()
