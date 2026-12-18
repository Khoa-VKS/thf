"""Unit tests for qlahs_app.sound_fx."""

import os
import tempfile
import threading
import unittest
import wave
from unittest import mock

from qlahs_app import sound_fx


class TestSoundFx(unittest.TestCase):
    def setUp(self):
        sound_fx._last_play_time = float("-inf")

    def test_wav_generation_creates_valid_mono_16bit_22050hz_wav(self):
        with tempfile.TemporaryDirectory() as tmp_dir:
            with mock.patch("qlahs_app.sound_fx.tempfile.gettempdir", return_value=tmp_dir):
                wav_path = sound_fx._get_cached_startup_wav()

                self.assertTrue(os.path.exists(wav_path))
                self.assertEqual(os.path.basename(wav_path), "qlahs_xp_startup.wav")

                with wave.open(wav_path, "rb") as wf:
                    self.assertEqual(wf.getnchannels(), 1)
                    self.assertEqual(wf.getsampwidth(), 2)
                    self.assertEqual(wf.getframerate(), 22050)
                    self.assertEqual(wf.getnframes(), int(22050 * 1.9))

                # Second call should reuse the cached file without re-synthesizing.
                with mock.patch(
                    "qlahs_app.sound_fx._synthesize_startup_pcm",
                    side_effect=AssertionError("Should use cached WAV"),
                ):
                    cached_path = sound_fx._get_cached_startup_wav()
                self.assertEqual(cached_path, wav_path)

    def test_qlahs_silent_suppresses_playback(self):
        with mock.patch.dict(os.environ, {"QLAHS_SILENT": "1"}):
            with mock.patch("winsound.PlaySound") as mock_play:
                self.assertFalse(sound_fx.play_startup_sound(force=False))
                self.assertFalse(sound_fx.play_startup_sound(force=True))
                mock_play.assert_not_called()

    def test_play_startup_sound_force_calls_winsound_without_raising(self):
        played_event = threading.Event()

        def _fake_play(path, flags):
            played_event.set()

        env = {k: v for k, v in os.environ.items() if k != "QLAHS_SILENT"}
        with tempfile.TemporaryDirectory() as tmp_dir:
            with (
                mock.patch.dict(os.environ, env, clear=True),
                mock.patch("qlahs_app.sound_fx.tempfile.gettempdir", return_value=tmp_dir),
                mock.patch("qlahs_app.sound_fx.get_resource_path", return_value=os.path.join(tmp_dir, "missing.wav")),
                mock.patch("winsound.PlaySound", side_effect=_fake_play) as mock_play,
            ):
                result = sound_fx.play_startup_sound(force=True)
                self.assertTrue(result)
                self.assertTrue(played_event.wait(timeout=2.0), "Playback thread did not invoke PlaySound")
                mock_play.assert_called_once()
                called_path, called_flags = mock_play.call_args[0]
                self.assertEqual(called_path, os.path.join(tmp_dir, "qlahs_xp_startup.wav"))
                import winsound
                self.assertEqual(called_flags, winsound.SND_FILENAME)

    def test_debounce_and_force_override(self):
        played_events = []
        done_lock = threading.Lock()
        all_done = threading.Event()

        def _fake_play(path, flags):
            with done_lock:
                played_events.append(path)
                if len(played_events) >= 2:
                    all_done.set()

        env = {k: v for k, v in os.environ.items() if k != "QLAHS_SILENT"}
        with tempfile.TemporaryDirectory() as tmp_dir:
            with (
                mock.patch.dict(os.environ, env, clear=True),
                mock.patch("qlahs_app.sound_fx.tempfile.gettempdir", return_value=tmp_dir),
                mock.patch("qlahs_app.sound_fx.get_resource_path", return_value=os.path.join(tmp_dir, "missing.wav")),
                mock.patch("winsound.PlaySound", side_effect=_fake_play),
                mock.patch("qlahs_app.sound_fx.time.monotonic", side_effect=[10.0, 10.1, 10.2]),
            ):
                self.assertTrue(sound_fx.play_startup_sound(force=False))
                self.assertFalse(sound_fx.play_startup_sound(force=False))
                self.assertTrue(sound_fx.play_startup_sound(force=True))
                self.assertTrue(all_done.wait(timeout=2.0), "Expected 2 playback calls")
                self.assertEqual(len(played_events), 2)

    def test_custom_startup_wav_preferred_when_present(self):
        played_event = threading.Event()
        env = {k: v for k, v in os.environ.items() if k != "QLAHS_SILENT"}

        with tempfile.TemporaryDirectory() as tmp_dir:
            custom_wav = os.path.join(tmp_dir, "startup.wav")
            with open(custom_wav, "wb") as f:
                f.write(b"RIFF")

            with (
                mock.patch.dict(os.environ, env, clear=True),
                mock.patch("qlahs_app.sound_fx.get_resource_path", return_value=custom_wav),
                mock.patch("winsound.PlaySound", side_effect=lambda *_: played_event.set()) as mock_play,
            ):
                self.assertTrue(sound_fx.play_startup_sound(force=True))
                self.assertTrue(played_event.wait(timeout=2.0))
                import winsound
                mock_play.assert_called_once_with(custom_wav, winsound.SND_FILENAME)

    def test_worker_swallows_winsound_exceptions(self):
        error_event = threading.Event()

        def _raising_play(*_args):
            error_event.set()
            raise RuntimeError("audio device unavailable")

        env = {k: v for k, v in os.environ.items() if k != "QLAHS_SILENT"}
        with tempfile.TemporaryDirectory() as tmp_dir:
            with (
                mock.patch.dict(os.environ, env, clear=True),
                mock.patch("qlahs_app.sound_fx.tempfile.gettempdir", return_value=tmp_dir),
                mock.patch("qlahs_app.sound_fx.get_resource_path", return_value=os.path.join(tmp_dir, "missing.wav")),
                mock.patch("winsound.PlaySound", side_effect=_raising_play),
            ):
                self.assertTrue(sound_fx.play_startup_sound(force=True))
                self.assertTrue(error_event.wait(timeout=2.0))

    def test_play_completion_sound_alias(self):
        self.assertIs(sound_fx.play_completion_sound, sound_fx.play_startup_sound)


if __name__ == "__main__":
    unittest.main()
