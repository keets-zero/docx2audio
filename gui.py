#!/usr/bin/env python3
"""
docx2audio GUI - three steps: pick a document, pick a voice, press create.
All conversion logic lives in docx2audio.py; this is only a shell around it.

    pip install python-docx edge-tts mutagen
    python gui.py
"""

import asyncio
import os
import queue
import re
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, ttk

import docx2audio as core

# Static imports so PyInstaller bundles the full dependency tree (edge-tts and
# mutagen are otherwise only imported lazily inside functions in the core).
try:
    import edge_tts   # noqa: F401
    import mutagen    # noqa: F401
    import certifi    # noqa: F401
    import aiohttp    # noqa: F401
except ImportError:
    pass  # from-source runs still work; convert() reports what's missing


def resource_path(name: str) -> Path:
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).parent))
    return base / name


# ---- avionics palette -------------------------------------------------------
BG      = "#0B0F14"
PANEL   = "#111823"
FIELD   = "#0E141D"
BORDER  = "#1E2A38"
FG      = "#C9D6E2"
DIM     = "#5C728A"
CYAN    = "#00E5FF"
GREEN   = "#39FF88"
AMBER   = "#FFB454"
MONO    = ("Consolas", 10)
MONO_S  = ("Consolas", 9)
BIG     = ("Consolas", 11, "bold")
HEAD    = ("Consolas", 16, "bold")

# ---- UI texts (sv/en) -------------------------------------------------------
T = {
    "sv": {
        "tag": "dokument -> ljudbok",
        "step1": "\u2460  VÄLJ DOKUMENT (Word, txt, md)",
        "no_file": "inget dokument valt",
        "step2": "\u2461  VÄLJ RÖST",
        "step3": "\u2462  SKAPA LJUDBOK",
        "stop": "AVBRYT",
        "open": "ÖPPNA MAPPEN",
        "adv_show": "Visa avancerat \u25b8",
        "adv_hide": "Dölj avancerat \u25be",
        "out": "Utmapp",
        "rate": "Talhastighet",
        "skip_ch": "Hoppa över kapitel",
        "skip_sec": "Hoppa över avsnitt",
        "author": "Författare (MP3-tagg)",
        "tables": "läs upp tabeller",
        "hint_skip": "kommaseparerat, t.ex. Facit, Ordlista",
        "ready": "Redo. Välj ett Word-dokument så sköter programmet resten.",
        "picked": "Valt: {}",
        "start_first": "Välj ett dokument först (knapp \u2460).",
        "working": "Skapar kapitel {} av {} ...",
        "chapter": "  klar: {}",
        "done": "KLART! {} ljudfiler ligger i mappen.",
        "stopped": "Avbrutet. Redan skapade kapitel finns kvar i mappen.",
        "voices_ok": "{} röster laddade.",
        "voices_fail": "Kunde inte hämta röstlistan ({}). Använder inbyggd lista.",
        "err": "FEL: {}",
        "female": "kvinna", "male": "man",
        "est": "Boken blir ungefär {:.1f} timmar ljud. Detta kan ta en stund - låt fönstret vara öppet.",
    },
    "en": {
        "tag": "document -> audiobook",
        "step1": "\u2460  CHOOSE DOCUMENT (Word, txt, md)",
        "no_file": "no document selected",
        "step2": "\u2461  CHOOSE VOICE",
        "step3": "\u2462  CREATE AUDIOBOOK",
        "stop": "STOP",
        "open": "OPEN FOLDER",
        "adv_show": "Show advanced \u25b8",
        "adv_hide": "Hide advanced \u25be",
        "out": "Output folder",
        "rate": "Speech rate",
        "skip_ch": "Skip chapters",
        "skip_sec": "Skip sections",
        "author": "Author (MP3 tag)",
        "tables": "read tables aloud",
        "hint_skip": "comma-separated, e.g. Index, Answer key",
        "ready": "Ready. Pick a Word document and the app does the rest.",
        "picked": "Selected: {}",
        "start_first": "Choose a document first (button \u2460).",
        "working": "Creating chapter {} of {} ...",
        "chapter": "  done: {}",
        "done": "DONE! {} audio files are in the folder.",
        "stopped": "Stopped. Finished chapters remain in the folder.",
        "voices_ok": "{} voices loaded.",
        "voices_fail": "Could not fetch the voice list ({}). Using built-in list.",
        "err": "ERROR: {}",
        "female": "female", "male": "male",
        "est": "This will be about {:.1f} hours of audio. It can take a while - keep the window open.",
    },
}

LANG_NAMES = {
    "sv": "Svenska", "en": "Engelska", "es": "Spanska", "de": "Tyska",
    "fr": "Franska", "fi": "Finska", "da": "Danska", "nb": "Norska",
    "it": "Italienska", "pt": "Portugisiska", "nl": "Nederländska",
    "pl": "Polska", "ru": "Ryska", "ja": "Japanska", "zh": "Kinesiska",
    "ar": "Arabiska", "tr": "Turkiska", "uk": "Ukrainska",
}
LANG_NAMES_EN = {
    "sv": "Swedish", "en": "English", "es": "Spanish", "de": "German",
    "fr": "French", "fi": "Finnish", "da": "Danish", "nb": "Norwegian",
    "it": "Italian", "pt": "Portuguese", "nl": "Dutch",
    "pl": "Polish", "ru": "Russian", "ja": "Japanese", "zh": "Chinese",
    "ar": "Arabic", "tr": "Turkish", "uk": "Ukrainian",
}

FALLBACK_VOICES = [
    {"ShortName": n, "Locale": n[:5], "Gender": g} for n, g in (
        ("sv-SE-SofieNeural", "Female"), ("sv-SE-MattiasNeural", "Male"),
        ("en-US-AriaNeural", "Female"), ("en-US-GuyNeural", "Male"),
        ("en-GB-SoniaNeural", "Female"), ("en-GB-RyanNeural", "Male"),
        ("es-ES-ElviraNeural", "Female"), ("es-ES-AlvaroNeural", "Male"),
        ("es-MX-DaliaNeural", "Female"), ("de-DE-KatjaNeural", "Female"),
        ("fr-FR-DeniseNeural", "Female"), ("fi-FI-SelmaNeural", "Female"),
        ("nb-NO-PernilleNeural", "Female"), ("da-DK-ChristelNeural", "Female"),
    )
]


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.ui = "sv"
        self.title("DOCX2AUDIO")
        ico = resource_path("docx2audio.ico")
        if ico.exists():
            try:
                self.iconbitmap(str(ico))
            except tk.TclError:
                pass
        self.configure(bg=BG)
        self.geometry("640x600")
        self.minsize(560, 520)
        self.resizable(True, True)

        self.docx_path = tk.StringVar()
        self.out_dir = tk.StringVar()
        self.rate = tk.IntVar(value=0)
        self.skip_chapters = tk.StringVar()
        self.skip_sections = tk.StringVar()
        self.read_tables = tk.BooleanVar(value=False)
        self.author = tk.StringVar()

        self._voices = []                 # [(display, shortname)]
        self._stop = threading.Event()
        self._q = queue.Queue()
        self._adv_visible = False
        self._total = 0
        self._done_dir = None

        self._build()
        self._poll()
        self._load_voices()

    # ---------------------------------------------------------------- texts
    def t(self, key):
        return T[self.ui][key]

    def _switch_lang(self, lang):
        if lang == self.ui:
            return
        self.ui = lang
        self._apply_texts()
        self._rebuild_voice_display()

    def _apply_texts(self):
        self.tagline.config(text="  //  " + self.t("tag"))
        self.btn_pick.config(text=self.t("step1"))
        if not self.docx_path.get():
            self.file_lbl.config(text=self.t("no_file"))
        self.step2_lbl.config(text=self.t("step2"))
        self.btn_start.config(text=self.t("step3"))
        self.btn_stop.config(text=self.t("stop"))
        self.btn_open.config(text=self.t("open"))
        self.adv_btn.config(text=self.t("adv_hide") if self._adv_visible
                            else self.t("adv_show"))
        self.lbl_out.config(text=self.t("out"))
        self.lbl_rate.config(text=self.t("rate"))
        self.lbl_skip_ch.config(text=self.t("skip_ch"))
        self.lbl_skip_sec.config(text=self.t("skip_sec"))
        self.lbl_author.config(text=self.t("author"))
        self.chk_tables.config(text=self.t("tables"))
        self.hint_ch.config(text="  " + self.t("hint_skip"))

    # ---------------------------------------------------------------- layout
    def _build(self):
        head = tk.Frame(self, bg=BG)
        head.pack(fill="x", padx=16, pady=(12, 4))
        tk.Label(head, text="DOCX2AUDIO", font=HEAD, fg=CYAN, bg=BG).pack(side="left")
        self.tagline = tk.Label(head, text="", font=MONO, fg=DIM, bg=BG)
        self.tagline.pack(side="left", pady=(6, 0))
        for code in ("en", "sv"):
            tk.Button(head, text=code.upper(), font=MONO_S, bg=FIELD, fg=DIM,
                      activebackground=BORDER, relief="flat", padx=6,
                      command=lambda c=code: self._switch_lang(c)
                      ).pack(side="right", padx=2)

        main = tk.Frame(self, bg=PANEL, highlightbackground=BORDER,
                        highlightthickness=1)
        main.pack(fill="x", padx=16, pady=6)

        # step 1
        self.btn_pick = tk.Button(main, text="", font=BIG, bg=FIELD, fg=CYAN,
                                  activebackground=BORDER, activeforeground=CYAN,
                                  relief="flat", pady=8, command=self._pick)
        self.btn_pick.pack(fill="x", padx=14, pady=(14, 2))
        self.file_lbl = tk.Label(main, text="", font=MONO_S, fg=DIM, bg=PANEL)
        self.file_lbl.pack(anchor="w", padx=16)

        # step 2
        self.step2_lbl = tk.Label(main, text="", font=BIG, fg=FG, bg=PANEL)
        self.step2_lbl.pack(anchor="w", padx=14, pady=(12, 2))
        self.voice_box = ttk.Combobox(main, font=MONO, state="readonly")
        self.voice_box.pack(fill="x", padx=14)

        # step 3
        row = tk.Frame(main, bg=PANEL)
        row.pack(fill="x", padx=14, pady=(14, 6))
        self.btn_start = tk.Button(row, text="", font=BIG, bg=FIELD, fg=GREEN,
                                   activebackground=BORDER, activeforeground=GREEN,
                                   relief="flat", pady=8, command=self._start)
        self.btn_start.pack(side="left", fill="x", expand=True)
        self.btn_stop = tk.Button(row, text="", font=MONO, bg=FIELD, fg=AMBER,
                                  activebackground=BORDER, relief="flat", padx=12,
                                  state="disabled", command=self._stop_click)
        self.btn_stop.pack(side="left", padx=(8, 0), fill="y")

        self.progress = ttk.Progressbar(main, mode="determinate")
        self.progress.pack(fill="x", padx=14, pady=(0, 4))

        self.btn_open = tk.Button(main, text="", font=MONO, bg=FIELD, fg=CYAN,
                                  activebackground=BORDER, relief="flat", pady=4,
                                  command=self._open_folder)
        # (packed only when done)

        # advanced toggle
        self.adv_btn = tk.Button(main, text="", font=MONO_S, bg=PANEL, fg=DIM,
                                 activebackground=PANEL, activeforeground=FG,
                                 relief="flat", command=self._toggle_adv)
        self.adv_btn.pack(anchor="w", padx=10, pady=(2, 6))

        self.adv = tk.Frame(main, bg=PANEL)
        self._build_adv(self.adv)

        # log
        logf = tk.Frame(self, bg=PANEL, highlightbackground=BORDER,
                        highlightthickness=1)
        logf.pack(fill="both", expand=True, padx=16, pady=(4, 14))
        self.log = tk.Text(logf, bg=FIELD, fg=FG, font=MONO_S, relief="flat",
                           state="disabled", wrap="word", height=8)
        self.log.pack(fill="both", expand=True, padx=1, pady=1)
        for tag, col in (("ok", GREEN), ("warn", AMBER), ("dim", DIM)):
            self.log.tag_configure(tag, foreground=col)

        self._apply_texts()
        self._say(self.t("ready"), "dim")

    def _build_adv(self, f):
        def lbl(text_key, row):
            l = tk.Label(f, text="", font=MONO_S, fg=DIM, bg=PANEL, anchor="w")
            l.grid(row=row, column=0, sticky="w", padx=4, pady=(6, 0))
            return l

        def entry(var, row, col=1, span=1):
            e = tk.Entry(f, textvariable=var, font=MONO, bg=FIELD, fg=FG,
                         insertbackground=CYAN, relief="flat",
                         highlightbackground=BORDER, highlightthickness=1)
            e.grid(row=row, column=col, columnspan=span, sticky="we",
                   padx=4, pady=(6, 0))
            return e

        self.lbl_out = lbl("out", 0); entry(self.out_dir, 0, span=2)
        self.lbl_rate = lbl("rate", 1)
        rf = tk.Frame(f, bg=PANEL); rf.grid(row=1, column=1, columnspan=2,
                                            sticky="we", padx=4, pady=(6, 0))
        self.rate_lbl = tk.Label(rf, text="+0%", font=MONO, fg=GREEN, bg=PANEL,
                                 width=5)
        self.rate_lbl.pack(side="right")
        tk.Scale(rf, from_=-30, to=40, orient="horizontal", variable=self.rate,
                 showvalue=False, bg=PANEL, troughcolor=FIELD,
                 highlightthickness=0,
                 command=lambda v: self.rate_lbl.config(
                     text=f"{self.rate.get():+d}%")
                 ).pack(side="left", fill="x", expand=True)
        self.lbl_skip_ch = lbl("skip_ch", 2); entry(self.skip_chapters, 2)
        self.hint_ch = tk.Label(f, text="", font=MONO_S, fg=DIM, bg=PANEL)
        self.hint_ch.grid(row=2, column=2, sticky="w")
        self.lbl_skip_sec = lbl("skip_sec", 3); entry(self.skip_sections, 3, span=2)
        self.lbl_author = lbl("author", 4); entry(self.author, 4, span=2)
        self.chk_tables = tk.Checkbutton(f, text="", variable=self.read_tables,
                                         font=MONO_S, fg=FG, bg=PANEL,
                                         activebackground=PANEL,
                                         activeforeground=FG, selectcolor=FIELD)
        self.chk_tables.grid(row=5, column=1, sticky="w", padx=4, pady=(6, 8))
        f.columnconfigure(1, weight=1)

    def _toggle_adv(self):
        self._adv_visible = not self._adv_visible
        if self._adv_visible:
            self.adv.pack(fill="x", padx=10, pady=(0, 8))
        else:
            self.adv.pack_forget()
        self.adv_btn.config(text=self.t("adv_hide") if self._adv_visible
                            else self.t("adv_show"))

    # ---------------------------------------------------------------- events
    def _pick(self):
        p = filedialog.askopenfilename(filetypes=[
            ("Dokument", "*.docx *.txt *.md *.markdown"),
            ("Word", "*.docx"), ("Text", "*.txt"), ("Markdown", "*.md")])
        if not p:
            return
        self.docx_path.set(p)
        self.file_lbl.config(text=self.t("picked").format(Path(p).name), fg=GREEN)
        if not self.out_dir.get():
            self.out_dir.set(str(Path(p).with_suffix("")) + "_ljudbok")
        self.btn_open.pack_forget()

    def _opts(self):
        sel = self.voice_box.get()
        short = dict(self._voices).get(sel) or sel.split("  ")[0] \
            or "sv-SE-SofieNeural"
        return core.Options(
            voice=short,
            rate=f"{self.rate.get():+d}%",
            skip_chapters=self.skip_chapters.get().split(","),
            skip_sections=self.skip_sections.get().split(","),
            read_tables=self.read_tables.get(),
            artist=self.author.get().strip(),
        )

    def _start(self):
        src = self.docx_path.get().strip()
        if not src:
            return self._say(self.t("start_first"), "warn")
        out = self.out_dir.get().strip() or str(Path(src).with_suffix("")) + "_ljudbok"
        opt = self._opts()
        try:
            chapters = core.extract_chapters(src, opt)
        except Exception as e:
            return self._say(self.t("err").format(e), "warn")
        if not chapters:
            return self._say(self.t("err").format("no chapters found"), "warn")

        self._total = len(chapters)
        total_h = sum(c.minutes for c in chapters) / 60
        self.progress.config(maximum=self._total, value=0)
        self._say(self.t("est").format(total_h), "dim")
        self._stop.clear()
        self._done_dir = out
        self.btn_start.config(state="disabled")
        self.btn_stop.config(state="normal")
        self.btn_open.pack_forget()

        def progress_line(msg):
            m = re.match(r"\[(\d+)/(\d+)\]\s*(.*?)\s*\(", msg)
            if m:
                self._q.put(("__prog__", (int(m.group(1)), m.group(3))))
            else:
                self._q.put(("__msg__", (msg, None)))

        def work():
            try:
                files = core.convert(src, out, opt, progress=progress_line,
                                     should_stop=self._stop.is_set)
                if self._stop.is_set():
                    self._q.put(("__msg__", (self.t("stopped"), "warn")))
                else:
                    self._q.put(("__done__", len(files)))
            except Exception as e:
                self._q.put(("__msg__", (self.t("err").format(e), "warn")))
            finally:
                self._q.put(("__finished__", None))

        threading.Thread(target=work, daemon=True).start()

    def _stop_click(self):
        self._stop.set()

    def _open_folder(self):
        if self._done_dir and os.name == "nt":
            os.startfile(self._done_dir)  # noqa: S606 - local folder, user-chosen

    # ---------------------------------------------------------------- voices
    def _load_voices(self):
        def work():
            try:
                voices = asyncio.run(core.list_voices(""))
                self._q.put(("__voices__", voices))
            except Exception as e:
                self._q.put(("__msg__", (self.t("voices_fail").format(
                    f"{type(e).__name__}: {e}"), "warn")))
                self._q.put(("__voices__", FALLBACK_VOICES))
        threading.Thread(target=work, daemon=True).start()

    def _display_name(self, v):
        names = LANG_NAMES if self.ui == "sv" else LANG_NAMES_EN
        code = v["Locale"][:2].lower()
        lang = names.get(code, v["Locale"])
        person = re.sub(r"Neural$", "", v["ShortName"].split("-")[-1])
        gender = self.t("female") if v.get("Gender") == "Female" else self.t("male")
        region = v["Locale"][3:] if len(v["Locale"]) > 3 else ""
        reg = f", {region}" if code in ("en", "es", "pt", "fr", "de", "zh", "ar") else ""
        return f"{lang}{reg} - {person} ({gender})"

    def _rebuild_voice_display(self, raw=None):
        raw = raw or getattr(self, "_raw_voices", [])
        if not raw:
            return
        self._raw_voices = raw
        FAV = ["sv", "en", "es"]
        def key(v):
            loc = v["Locale"].lower()
            for i, f in enumerate(FAV):
                if loc.startswith(f):
                    return (i, loc, v["ShortName"])
            return (len(FAV), loc, v["ShortName"])
        ordered = sorted(raw, key=key)
        self._voices = [(self._display_name(v), v["ShortName"]) for v in ordered]
        self.voice_box["values"] = [d for d, _ in self._voices]
        cur = self.voice_box.get()
        if cur not in [d for d, _ in self._voices]:
            self.voice_box.set(self._voices[0][0])

    # ------------------------------------------------------------------- log
    def _say(self, msg, tag=None):
        self.log.configure(state="normal")
        self.log.insert("end", msg + "\n", tag or ())
        self.log.see("end")
        self.log.configure(state="disabled")

    def _poll(self):
        try:
            while True:
                kind, payload = self._q.get_nowait()
                if kind == "__msg__":
                    self._say(*payload)
                elif kind == "__prog__":
                    i, title = payload
                    self.progress.config(value=i - 1)
                    self._say(self.t("working").format(i, self._total))
                    self._say(self.t("chapter").format(title), "dim")
                elif kind == "__done__":
                    self.progress.config(value=self._total)
                    self._say(self.t("done").format(payload), "ok")
                    self.btn_open.pack(fill="x", padx=14, pady=(0, 10))
                elif kind == "__voices__":
                    self._rebuild_voice_display(payload)
                    self._say(self.t("voices_ok").format(len(payload)), "dim")
                elif kind == "__finished__":
                    self.btn_start.config(state="normal")
                    self.btn_stop.config(state="disabled")
        except queue.Empty:
            pass
        self.after(150, self._poll)


if __name__ == "__main__":
    App().mainloop()
