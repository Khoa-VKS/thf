#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Thread-safe Windows audio utility for QLAHS startup and completion chimes."""

import math
import os
import struct
import tempfile
import threading
import time
import wave

from qlahs_app.config import get_resource_path

_DEBOUNCE_SECONDS = 0.5
_SAMPLE_RATE = 22050
_TOTAL_DURATION = 1.9
_STARTUP_NOTES = (
    (311.13, 0.00, 0.55, 0.25),
    (466.16, 0.14, 0.65, 0.22),
    (415.30, 0.30, 0.70, 0.22),
    (622.25, 0.48, 0.90, 0.25),
    (932.33, 0.68, 1.15, 0.20),
)
_STARTUP_WAV_NAME = "qlahs_xp_startup.wav"

_play_lock = threading.Lock()
_wav_cache_lock = threading.Lock()
_last_play_time = float("-inf")


def _synthesize_startup_pcm() -> bytes:
    """Synthesize the 5-note Windows XP style startup chime as 16-bit mono PCM."""
    n_samples = int(_SAMPLE_RATE * _TOTAL_DURATION)
    buf = [0.0] * n_samples
    for freq, start_t, dur, amp in _STARTUP_NOTES:
        s_idx = int(start_t * _SAMPLE_RATE)
        e_idx = min(n_samples, int((start_t + dur) * _SAMPLE_RATE))
        for i in range(s_idx, e_idx):
            t = (i - s_idx) / _SAMPLE_RATE
            env = min(1.0, t / 0.04) * math.exp(-3.2 * t / dur)
            val = math.sin(2 * math.pi * freq * t) + 0.25 * math.sin(4 * math.pi * freq * t)
            buf[i] += amp * env * val

    pcm = bytearray()
    for sample in buf:
        clamped = max(-1.0, min(1.0, sample))
        pcm += struct.pack("<h", int(clamped * 32767 * 0.7))
    return bytes(pcm)


def _get_cached_startup_wav() -> str:
    """Return path to cached startup WAV in temp dir, generating it once if missing."""
    tmp_dir = tempfile.gettempdir()
    tmp_wav = os.path.join(tmp_dir, _STARTUP_WAV_NAME)
    with _wav_cache_lock:
        if os.path.exists(tmp_wav) and os.path.getsize(tmp_wav) > 0:
            return tmp_wav

        pcm = _synthesize_startup_pcm()
        fd, part_path = tempfile.mkstemp(prefix="qlahs_xp_", suffix=".wav.tmp", dir=tmp_dir)
        os.close(fd)
        try:
            with wave.open(part_path, "wb") as wf:
                wf.setnchannels(1)
                wf.setsampwidth(2)
                wf.setframerate(_SAMPLE_RATE)
                wf.writeframes(pcm)
            os.replace(part_path, tmp_wav)
        except Exception:
            if os.path.exists(part_path):
                try:
                    os.remove(part_path)
                except OSError:
                    pass
            raise
    return tmp_wav


def play_startup_sound(force: bool = False) -> bool:
    """Play the Windows XP style startup sound asynchronously on a daemon thread.

    Returns True if playback was scheduled, or False if suppressed by
    QLAHS_SILENT=1 or the debounce window.
    """
    global _last_play_time

    if os.environ.get("QLAHS_SILENT") == "1":
        return False

    now = time.monotonic()
    with _play_lock:
        if not force and (now - _last_play_time) < _DEBOUNCE_SECONDS:
            return False
        _last_play_time = now

    def _worker() -> None:
        try:
            import winsound

            custom_wav = get_resource_path("startup.wav")
            if custom_wav and os.path.exists(custom_wav):
                winsound.PlaySound(custom_wav, winsound.SND_FILENAME)
                return

            tmp_wav = _get_cached_startup_wav()
            winsound.PlaySound(tmp_wav, winsound.SND_FILENAME)
        except Exception:
            pass

    threading.Thread(target=_worker, daemon=True).start()
    return True


play_completion_sound = play_startup_sound
