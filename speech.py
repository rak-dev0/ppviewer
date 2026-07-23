"""Text-to-speech for PPViewer.

Speech must never run on the Tk main thread - a blocking utterance would freeze
the window for the length of the notes. One dedicated worker thread owns the
speech driver; the UI only posts messages to a queue.

Two drivers, best-first:

  SAPI via COM (Windows)  - Speak(text, ASYNC) returns immediately and
                            Speak("", PURGE) cancels instantly. Reliable.
  pyttsx3 (fallback)      - portable, but its run loop desyncs after a stop():
                            the next runAndWait() can return early and silently
                            truncate the utterance. Only used if SAPI is absent.

Callbacks fire on the worker thread. Callers must marshal back to Tk with
root.after(0, ...).
"""

import os
import queue
import re
import shutil
import sys
import tempfile
import threading
import time
import wave

SVSF_ASYNC = 1
SVSF_PURGE = 2
# Without IS_NOT_XML, SAPI parses "<" in the notes as markup, which both mangles
# the speech and shifts every word offset out of step with the displayed text.
SVSF_IS_NOT_XML = 16

ONECORE_KEY = r"SOFTWARE\Microsoft\Speech_OneCore\Voices\Tokens"

# The event sink is instantiated by win32com, so it can't take constructor args.
# One worker thread owns one driver, so a module-level holder is enough.
# Holds (callback, stream_number) for the utterance currently being spoken.
_WORD_CB = [None]

_SENTENCE = re.compile(r"(?<=[.!?])\s+|\n+")
_ABBREVIATIONS = {
    "dr", "mr", "mrs", "ms", "prof", "sr", "jr", "st", "vs", "etc", "approx",
    "fig", "no", "inc", "ltd", "co", "dept", "est", "eg", "e.g", "ie", "i.e",
    "al", "cf", "vol", "min", "max", "avg", "jan", "feb", "mar", "apr", "jun",
    "jul", "aug", "sep", "sept", "oct", "nov", "dec",
}
CHUNK_CHARS = 240
IDLE_PUMP_S = 0.05      # how often an idle worker services its COM apartment
# Audio starts a little after PlaySound returns, so real playback outlasts the
# WAV's nominal duration by ~0.10-0.20s on this hardware. Hold past the end by
# more than that, or the next utterance clips this one's tail.
TAIL_MARGIN = 0.30


def chunk_text(text):
    """Split into sentence-ish chunks so Stop can interrupt promptly."""
    parts = [p.strip() for p in _SENTENCE.split(text or "") if p and p.strip()]
    chunks, cur = [], ""
    for p in parts:
        if len(cur) + len(p) + 1 <= CHUNK_CHARS or not cur:
            cur = f"{cur} {p}".strip()
        else:
            chunks.append(cur)
            cur = p
    if cur:
        chunks.append(cur)
    return chunks


def _is_false_break(text, dot):
    """True when the period at `dot` does not end a sentence.

    Covers the cases that used to shred the text: a decimal point (1.5), an
    initial (J. Smith), and common abbreviations. This only affects where the
    highlight is anchored - the neural driver hands Piper the whole string
    regardless - but wrong anchors are still worth avoiding.
    """
    if text[dot] != ".":
        return False
    if dot + 1 < len(text) and text[dot + 1].isdigit() \
            and dot > 0 and text[dot - 1].isdigit():
        return True                       # 1.5
    start = dot
    while start > 0 and (text[start - 1].isalpha() or text[start - 1] == "."):
        start -= 1
    word = text[start:dot]
    if len(word) == 1 and word.isupper():
        return True                       # initial, e.g. "J."
    return word.lower().rstrip(".") in _ABBREVIATIONS


def sentence_spans(text):
    """Sentence boundaries as (start, end) offsets into `text`.

    Offsets, not substrings: the highlighting maps character positions onto Tk
    indices, so anything that strips or rejoins loses the mapping.
    """
    text = text or ""
    spans, pos = [], 0
    for m in _SENTENCE.finditer(text):
        end = m.start()
        if end > 0 and _is_false_break(text, end - 1):
            continue
        if text[pos:end].strip():
            spans.append((pos, end))
        pos = m.end()
    if pos < len(text) and text[pos:].strip():
        spans.append((pos, len(text)))
    return spans or ([(0, len(text))] if text.strip() else [])


def word_spans(text, start, end):
    """(offset, length) of each word in text[start:end], in full-text coords."""
    out, i = [], start
    while i < end:
        while i < end and text[i].isspace():
            i += 1
        j = i
        while j < end and not text[j].isspace():
            j += 1
        if j > i:
            out.append((i, j - i))
        i = j
    return out


def _wpm_to_sapi(wpm):
    """SAPI rate is -10..10, not words per minute; 0 is roughly 200 wpm."""
    return max(-10, min(10, int(round((int(wpm) - 200) / 25.0))))


class _SapiEventSink:
    """Fires on the worker's STA thread while messages are being pumped."""

    def OnWord(self, StreamNumber, StreamPosition, CharacterPosition, Length):
        entry = _WORD_CB[0]
        if entry is None:
            return
        cb, stream = entry
        # Purging is not instantaneous: SAPI keeps delivering word events that
        # the cancelled utterance had already queued. Without this check they
        # get attributed to the next utterance and, after a seek, re-based with
        # the wrong offset - highlighting nonsense mid-word.
        if StreamNumber != stream:
            return
        try:
            cb(CharacterPosition, Length)
        except Exception:
            pass


class _SapiDriver:
    name = "SAPI"
    # The worker polls between async chunks, so it cancels itself. Calling in
    # from another thread would touch this STA's COM object cross-apartment.
    needs_external_stop = False
    reports_words = True

    def __init__(self):
        import pythoncom
        import win32com.client
        pythoncom.CoInitialize()
        self._pythoncom = pythoncom
        try:
            # Gives us word-boundary events; needs PumpWaitingMessages() to fire.
            self.voice = win32com.client.DispatchWithEvents("SAPI.SpVoice",
                                                            _SapiEventSink)
        except Exception:
            self.voice = win32com.client.Dispatch("SAPI.SpVoice")
            self.reports_words = False

        self._tokens = {}
        self._order = []
        try:
            tokens = self.voice.GetVoices()
            for i in range(tokens.Count):
                t = tokens.Item(i)
                self._tokens[t.Id] = t
                self._order.append(t.Id)
        except Exception:
            pass
        self._add_onecore_voices(win32com.client)

    def _add_onecore_voices(self, wc):
        """Windows ships better OneCore voices that SAPI's own GetVoices() hides.
        They bind fine once you name the token explicitly."""
        import winreg
        try:
            key = winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, ONECORE_KEY)
        except OSError:
            return
        seen = {self._describe(t) for t in self._tokens.values()}
        with key:
            try:
                count = winreg.QueryInfoKey(key)[0]
            except OSError:
                return
            for i in range(count):
                try:
                    name = winreg.EnumKey(key, i)
                    tid = f"HKEY_LOCAL_MACHINE\\{ONECORE_KEY}\\{name}"
                    tok = wc.Dispatch("SAPI.SpObjectToken")
                    tok.SetId(tid)
                    desc = tok.GetDescription()
                except Exception:
                    continue
                if desc in seen:          # same voice already exposed by SAPI
                    continue
                seen.add(desc)
                self._tokens[tid] = tok
                self._order.append(tid)

    @staticmethod
    def _describe(tok):
        try:
            return tok.GetDescription()
        except Exception:
            return ""

    def voices(self):
        return [(vid, self._describe(self._tokens[vid]) or vid)
                for vid in self._order]

    def set_voice(self, vid):
        tok = self._tokens.get(vid)
        if tok is not None:
            self.voice.Voice = tok

    def set_rate(self, wpm):
        self.voice.Rate = _wpm_to_sapi(wpm)

    def _flush_stale_events(self):
        """Deliver and discard word events left over from a purged utterance.

        Purging is asynchronous, so the previous utterance's queued word events
        are still in flight. They cannot be filtered after the fact: SAPI
        restarts stream numbering once its queue drains, so a stale event and a
        fresh one both arrive as StreamNumber 1. Draining them here - with no
        callback installed, so they are dropped - is the only reliable fix.
        Without it, a seek re-bases the leftovers against the new offset and
        highlights nonsense mid-word.
        """
        _WORD_CB[0] = None
        deadline = time.time() + 0.3          # bounded; normally ~20ms
        while time.time() < deadline:
            self._pythoncom.PumpWaitingMessages()
            try:
                if self.voice.WaitUntilDone(10):
                    break
            except Exception:
                break
        for _ in range(3):                    # drain what the purge just posted
            self._pythoncom.PumpWaitingMessages()

    def speak(self, text, cancel, word_cb=None):
        """Speak asynchronously, pumping COM messages so word events arrive and
        polling the cancel flag so Stop lands in ~0.15s."""
        self._flush_stale_events()
        try:
            stream = self.voice.Speak(text, SVSF_ASYNC | SVSF_IS_NOT_XML)
            # Install only once we know our stream number. Nothing is lost by
            # waiting: events aren't delivered until PumpWaitingMessages below.
            _WORD_CB[0] = (word_cb, stream) if word_cb else None
            while True:
                if cancel.is_set():
                    self.stop()
                    return False
                try:
                    # Pump first: WaitUntilDone blocks without dispatching
                    # events, so word callbacks would arrive in bursts.
                    self._pythoncom.PumpWaitingMessages()
                    if self.voice.WaitUntilDone(20):
                        return True
                except Exception:
                    # Report "not completed" so an error ends Play All rather
                    # than silently skipping to the next slide.
                    return False
        finally:
            _WORD_CB[0] = None

    def idle(self):
        """Service the apartment while no utterance is playing.

        This thread owns a COM STA, which has a hidden message window. An STA
        that never pumps blocks anything trying to marshal into it, and that
        showed up as event-loop freezes of over 1.5 seconds on the Tk thread
        while the user dragged the window - Windows runs a modal move loop
        during a drag, which is when it bites. Cheap: a few calls per second.
        """
        try:
            self._pythoncom.PumpWaitingMessages()
        except Exception:
            pass

    def stop(self):
        try:
            # Async purge: a synchronous one blocks until the audio buffer drains.
            self.voice.Speak("", SVSF_PURGE | SVSF_ASYNC)
        except Exception:
            pass

    def shutdown(self):
        self.stop()
        # Release the event sink before tearing the apartment down, or
        # interpreter exit can hang waiting on it.
        try:
            self.voice.close()
        except Exception:
            pass
        self.voice = None
        for fn in (self._pythoncom.PumpWaitingMessages,
                   self._pythoncom.CoUninitialize):
            try:
                fn()
            except Exception:
                pass


class _Pyttsx3Driver:
    name = "pyttsx3"
    # runAndWait() blocks the worker, so only an outside caller can break in.
    needs_external_stop = True
    # No usable word timings here, so the UI skips highlighting on this driver.
    reports_words = False

    def __init__(self):
        import pyttsx3
        self.engine = pyttsx3.init()

    def voices(self):
        try:
            return [(v.id, v.name) for v in self.engine.getProperty("voices")]
        except Exception:
            return []

    def set_voice(self, vid):
        self.engine.setProperty("voice", vid)

    def set_rate(self, wpm):
        self.engine.setProperty("rate", int(wpm))

    def speak(self, text, cancel, word_cb=None):
        # No async mode here, so cancellation only lands between chunks.
        for chunk in chunk_text(text):
            if cancel.is_set():
                return False
            self.engine.say(chunk)
            self.engine.runAndWait()
        return not cancel.is_set()

    def idle(self):
        """No apartment to service on this driver."""

    def stop(self):
        try:
            self.engine.stop()
        except Exception:
            pass

    def shutdown(self):
        self.stop()


class _PiperDriver:
    """Neural voices via Piper.

    Unlike SAPI this is not a streaming engine - it synthesizes a whole waveform,
    so there is no word event to subscribe to. The complete utterance is rendered
    to one WAV and played as a single sound; word positions are interpolated from
    each sentence's true duration (its sample count), re-anchoring per sentence so
    drift cannot accumulate over a long passage.

    Playback uses winsound, so this driver is Windows-only for now. On other
    platforms construction fails and the engine falls back to a system voice or
    to no TTS - viewing is unaffected either way.
    """

    name = "Piper"
    needs_external_stop = True     # playback is stopped from outside the worker
    reports_words = True
    word_timing = "estimated"

    def __init__(self):
        if sys.platform != "win32":
            # No cross-platform playback wired up yet; fail cleanly so
            # _make_drivers drops us and the app degrades instead of crashing.
            raise RuntimeError("Piper playback is Windows-only in this build")
        import winsound                     # stdlib; no extra playback dep
        import voices
        if not voices.installed():
            raise RuntimeError("no neural voice models downloaded")
        self._winsound = winsound
        self._voices_mod = voices
        self._loaded = {}                   # model name -> PiperVoice
        self._current = voices.installed()[0][0]
        self._rate = 1.0
        self._tmpdir = tempfile.mkdtemp(prefix="ppviewer_tts_")
        self._seq = 0

    # -- driver contract ---------------------------------------------------

    def voices(self):
        out = []
        for name, label, gender in self._voices_mod.installed():
            out.append((self._voices_mod.voice_id(name),
                        f"{label} - neural {gender}"))
        return out

    def set_voice(self, vid):
        name = self._voices_mod.name_from_id(vid)
        if name and self._voices_mod.is_downloaded(name):
            self._current = name
            self._warm(name)

    def _warm(self, name):
        """Load the model ahead of time, on its own thread.

        Cold load is ~4s and would otherwise be paid on the first Speak. It must
        NOT run on the speech worker: that thread has to keep calling idle() to
        pump SAPI's COM apartment, and a 4s pause there is exactly what used to
        freeze the UI during a window drag.
        """
        if name in self._loaded:
            return

        def load():
            try:
                from piper import PiperVoice
                v = PiperVoice.load(self._voices_mod.model_path(name))
                self._loaded.setdefault(name, v)
            except Exception:
                pass

        threading.Thread(target=load, name="piper-warm", daemon=True).start()

    def set_rate(self, wpm):
        # Piper speaks at a length scale rather than words per minute; invert so
        # a higher rate means shorter audio.
        self._rate = max(0.4, min(2.5, float(wpm) / 190.0))

    def idle(self):
        """Nothing to service - no COM apartment on this driver."""

    def stop(self):
        try:
            self._winsound.PlaySound(None, self._winsound.SND_PURGE)
        except Exception:
            pass

    def shutdown(self):
        self.stop()
        self._loaded.clear()
        try:
            shutil.rmtree(self._tmpdir, ignore_errors=True)
        except Exception:
            pass

    # -- synthesis ---------------------------------------------------------

    def _voice(self):
        """Load on first use: importing piper and reading the model costs ~4s,
        which must not be paid at startup or on the Tk thread."""
        v = self._loaded.get(self._current)
        if v is None:
            from piper import PiperVoice
            v = PiperVoice.load(self._voices_mod.model_path(self._current))
            self._loaded[self._current] = v
        return v

    def render(self, text, cancel):
        """Synthesize the WHOLE utterance into one WAV.

        The complete text goes to Piper in a single call so it does its own
        sentence segmentation, phonemization and prosody. Splitting first and
        synthesizing the pieces separately mangled abbreviations and decimals -
        "Dr. Smith and Mr. Jones reviewed it." arrived as five fragments, each
        spoken with sentence-final intonation.

        Returns (path, seconds, chunk_seconds) or None if cancelled.
        chunk_seconds holds each sentence's true duration, used to anchor the
        highlight.
        """
        from piper import SynthesisConfig
        voice = self._voice()
        cfg = SynthesisConfig(length_scale=1.0 / self._rate)

        frames, chunk_seconds = [], []
        rate = width = channels = None
        for chunk in voice.synthesize(text, syn_config=cfg):
            if cancel.is_set():
                return None            # Stop must work during synthesis too
            if rate is None:
                rate = chunk.sample_rate
                width = chunk.sample_width
                channels = chunk.sample_channels
            data = chunk.audio_int16_bytes
            frames.append(data)
            chunk_seconds.append(
                len(data) / float(rate * width * channels))
        if not frames:
            return None

        self._seq += 1
        path = os.path.join(self._tmpdir, f"u{self._seq}.wav")
        with wave.open(path, "wb") as wf:
            wf.setnchannels(channels)
            wf.setsampwidth(width)
            wf.setframerate(rate)
            wf.writeframes(b"".join(frames))
        return path, sum(chunk_seconds), chunk_seconds

    def speak(self, text, cancel, word_cb=None):
        try:
            rendered = self.render(text, cancel)
        except Exception:
            return False
        if rendered is None:
            return False
        path, seconds, chunk_seconds = rendered
        if cancel.is_set():
            return False

        # One sound for the whole utterance. Per-sentence playback used to be
        # preempted by the next PlaySound - winsound stops the current sound
        # when a new one starts - which cut the last 100-200ms off every
        # sentence. With no internal boundaries there is nothing to preempt.
        self._winsound.PlaySound(
            path, self._winsound.SND_FILENAME | self._winsound.SND_ASYNC)
        started = time.monotonic()
        try:
            self._emit_words(text, chunk_seconds, seconds, started, cancel, word_cb)
            # Hold past the nominal duration: the device starts a little after
            # PlaySound returns, so returning at exactly `seconds` would let the
            # NEXT utterance clip this one's tail.
            while not cancel.is_set():
                if time.monotonic() - started >= seconds + TAIL_MARGIN:
                    break
                time.sleep(0.02)
            return not cancel.is_set()
        finally:
            if cancel.is_set():
                self.stop()

    def _emit_words(self, text, chunk_seconds, seconds, started, cancel, word_cb):
        """Move the highlight in step with the playback clock.

        Each Piper chunk is one sentence and carries its true duration, so when
        the chunk count matches our own sentence split we anchor per sentence and
        interpolate words inside it by length - drift cannot accumulate. When the
        counts disagree (abbreviations, decimals) we fall back to spreading the
        total duration over every word: a coarser highlight, never wrong audio.
        """
        if not word_cb:
            return
        spans = sentence_spans(text)
        if len(spans) == len(chunk_seconds):
            groups = list(zip(spans, chunk_seconds))
        else:
            groups = [((0, len(text)), seconds)]

        base = 0.0
        for (start, end), dur in groups:
            words = word_spans(text, start, end)
            weight = sum(n + 1 for _, n in words) or 1
            elapsed = base
            for offset, length in words:
                if cancel.is_set():
                    return
                try:
                    word_cb(offset, length)
                except Exception:
                    pass
                elapsed += dur * (length + 1) / weight
                while not cancel.is_set():
                    behind = elapsed - (time.monotonic() - started)
                    if behind <= 0:
                        break
                    time.sleep(min(0.02, behind))
            base += dur


def _make_drivers():
    """Build every driver that works here, best system driver first.

    Both kinds can coexist: neural voices sound better, SAPI reports true word
    boundaries. Keeping both means the exact highlighting stays available instead
    of being traded away permanently for voice quality.
    """
    drivers, errors = [], []
    for factory in (_SapiDriver, _Pyttsx3Driver):
        try:
            drivers.append(factory())
            break                      # one system driver is enough
        except Exception as e:
            errors.append(f"{factory.name}: {type(e).__name__}: {e}")
    try:
        drivers.append(_PiperDriver())
    except Exception as e:
        errors.append(f"{_PiperDriver.name}: {type(e).__name__}: {e}")
    return drivers, " | ".join(errors)


class SpeechEngine:
    def __init__(self):
        self._q = queue.Queue()
        self._cancel = threading.Event()
        self._ready = threading.Event()
        self._speaking = threading.Event()
        # Every utterance gets a token. Callbacks carry it so the UI can drop
        # events from an utterance that has already been superseded - without
        # this, a cancelled utterance's on_done can land after the replacement's
        # on_start, and its word events paint highlights into the wrong text.
        self._lock = threading.Lock()
        self._issued = 0            # last token handed out
        self._stopped_thru = 0      # every token <= this has been cancelled
        self._driver = None         # driver owning the selected voice
        self._drivers = []
        self._owner = {}            # voice id -> driver
        self.available = False
        self.driver_name = ""
        self.error = ""
        self.voices = []
        self._thread = threading.Thread(target=self._run, name="tts", daemon=True)
        self._thread.start()

    # -- worker ------------------------------------------------------------

    def _run(self):
        # Drivers must be created on the thread that will drive them: SAPI's
        # COM apartment and pyttsx3's loop are both thread-affine.
        self._drivers, self.error = _make_drivers()
        for drv in self._drivers:
            try:
                for vid, label in drv.voices():
                    self._owner[vid] = drv
                    self.voices.append((vid, label))
            except Exception:
                pass
        if self._drivers:
            self._driver = self._drivers[0]
            self.available = True
            self.driver_name = self._driver.name
        self._ready.set()
        if not self.available:
            return

        while True:
            # Poll rather than block: the driver's COM apartment has to be
            # serviced even when nothing is playing, or the Tk thread stalls
            # for seconds during a window drag. See _SapiDriver.idle().
            try:
                item = self._q.get(timeout=IDLE_PUMP_S)
            except queue.Empty:
                for drv in self._drivers:
                    drv.idle()
                continue
            if item is None:
                break
            kind, payload = item

            if kind == "config":
                key, value = payload
                try:
                    if key == "voice":
                        # Selecting a voice also selects the driver that owns it.
                        owner = self._owner.get(value)
                        if owner is not None:
                            self._driver = owner
                            self.driver_name = owner.name
                        self._driver.set_voice(value)
                    else:
                        # Rate applies to every driver, so switching voice
                        # mid-session keeps the speed the user chose.
                        for drv in self._drivers:
                            drv.set_rate(value)
                except Exception:
                    pass
                continue

            token, text, on_start, on_done, on_word, base = payload

            # Claim the utterance and clear the cancel flag together. If these
            # were separate, a stop() landing in between would be wiped by the
            # clear() and we'd speak on regardless.
            with self._lock:
                stale = token <= self._stopped_thru
                if not stale:
                    self._cancel.clear()
            if stale:
                if on_done:
                    self._safe(on_done, token, True)
                continue

            self._speaking.set()
            if on_start:
                self._safe(on_start, token)
            completed = False

            def word_cb(char_pos, length):
                # Offsets are relative to the text we handed the driver; when
                # seeking we speak a substring, so re-base to the full notes.
                self._safe(on_word, token, base + char_pos, length)

            try:
                completed = self._driver.speak(
                    text, self._cancel, word_cb if on_word else None)
            except Exception:
                # A driver hiccup shouldn't kill the worker; drop this
                # utterance and stay alive for the next one.
                self._driver.stop()
            finally:
                self._speaking.clear()
                if on_done:
                    self._safe(on_done, token, not completed)

        self.teardown_drivers()

    @staticmethod
    def _safe(fn, *args):
        try:
            fn(*args)
        except Exception:
            pass

    # -- public API --------------------------------------------------------

    def wait_ready(self, timeout=8.0):
        self._ready.wait(timeout)
        return self.available

    @property
    def is_speaking(self):
        return self._speaking.is_set()

    @property
    def reports_words(self):
        """True when the active driver emits word-boundary events."""
        return bool(self._driver is not None
                    and getattr(self._driver, "reports_words", False))

    @property
    def word_timing(self):
        """'exact' (SAPI word events), 'estimated' (neural), or 'none'."""
        if not self.reports_words:
            return "none"
        return getattr(self._driver, "word_timing", "exact")

    def speak(self, text, on_start=None, on_done=None, on_word=None,
              base_offset=0):
        """Queue text, interrupting whatever is playing. Returns an utterance
        token (0 if nothing was queued); every callback is passed it as its
        first argument so callers can ignore superseded utterances.

        `base_offset` is added to every reported word position, so a caller that
        seeks by speaking notes[n:] still gets offsets into the full notes.
        """
        if not self.available or not (text or "").strip():
            return 0
        with self._lock:
            # Read _issued before bumping it, or this utterance cancels itself.
            self._stopped_thru = self._issued
            self._cancel.set()
            self._issued += 1
            token = self._issued
        self._halt_driver()
        self._q.put(("speak",
                     (token, text, on_start, on_done, on_word, base_offset)))
        return token

    def _halt_driver(self):
        """Drop pending utterances and break into a driver that can't self-cancel.
        SAPI's worker polls the cancel flag and purges on its own thread, so
        reaching in from here would be a cross-apartment COM call."""
        self._drain()
        if (self._driver is not None and self._speaking.is_set()
                and getattr(self._driver, "needs_external_stop", False)):
            self._driver.stop()

    def _drain(self):
        """Drop queued utterances, keeping config changes and any shutdown."""
        keep = []
        while True:
            try:
                item = self._q.get_nowait()
            except queue.Empty:
                break
            if item is None or item[0] == "config":
                keep.append(item)
        for item in keep:
            self._q.put(item)

    def stop(self):
        """Cancel current playback and drop anything queued behind it."""
        with self._lock:
            self._stopped_thru = self._issued
            self._cancel.set()
        self._halt_driver()

    def set_voice(self, voice_id):
        self._q.put(("config", ("voice", voice_id)))

    def set_rate(self, rate):
        self._q.put(("config", ("rate", int(rate))))

    def shutdown(self):
        self.stop()
        self._q.put(None)

    def teardown_drivers(self):
        """Release every driver. Called from the worker as it exits."""
        for drv in self._drivers:
            try:
                drv.shutdown()
            except Exception:
                pass
