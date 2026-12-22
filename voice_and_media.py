"""
voice_and_media.py
منظومة الصوت والوسائط التفاعلية (مربوطة بنظافة بـ AIChatPanel المحدّث):
1) تسجيل الصوت وإرساله للمساعد (🎤) باستخدام أزرار AIChatPanel المدمجة دون تكرار.
2) التحدث المباشر بصوت بشري احترافي عبر edge-tts جملة بجملة (🗣️ Live Voice).
3) تحويل خيار إنشاء الصور في قائمة (+) إلى وضع تخطيط وتنفيذ تفاعلي (🎨).
"""

from __future__ import annotations

import asyncio
import datetime
import logging
import os
import re
import time

from PySide6.QtCore import QThread, QTimer, QUrl, Signal
from PySide6.QtWidgets import QFrame, QHBoxLayout, QLabel, QPushButton

from ai_settings import detect_capabilities, get_api_key, load_ai_config
from theme_icons import get_user_data_dir

logger = logging.getLogger(__name__)

try:
    from PySide6.QtMultimedia import (
        QAudioInput,
        QAudioOutput,
        QMediaCaptureSession,
        QMediaDevices,
        QMediaFormat,
        QMediaPlayer,
        QMediaRecorder,
    )
    HAS_AUDIO = True
except ImportError:
    HAS_AUDIO = False

try:
    import edge_tts
    HAS_EDGE_TTS = True
except ImportError:
    HAS_EDGE_TTS = False

try:
    import requests
    HAS_REQUESTS = True
except ImportError:
    HAS_REQUESTS = False


VOICE_DIR = os.path.join(get_user_data_dir(), "temp_voice")
_HTTP_SESSION = requests.Session() if HAS_REQUESTS else None


def _safe_remove_file(path: str | None) -> None:
    if path and os.path.exists(path):
        try:
            os.remove(path)
        except OSError:
            pass


def _cleanup_stale_voice_files(max_age_seconds: int = 3600) -> None:
    """حذف الملفات الصوتية المؤقتة القديمة المتبقية من جلسات سابقة."""
    if not os.path.isdir(VOICE_DIR):
        return
    now = time.time()
    try:
        for entry in os.scandir(VOICE_DIR):
            if entry.is_file() and entry.name.startswith(("voice_", "tts_")):
                try:
                    if (now - entry.stat().st_mtime) > max_age_seconds:
                        os.remove(entry.path)
                except OSError:
                    pass
    except OSError:
        pass


# ==============================================================================
# 1. تنظيف وتقسيم النص + خيط النطق المتدفق (edge-tts) + تحويل الصوت لنص (Whisper)
# ==============================================================================

def _clean_text_for_speech(text: str) -> str:
    s = re.sub(r"```[\s\S]*?```", " ", text)
    s = re.sub(r"\[نُفّذ:[\s\S]*?\]", " ", s)
    s = re.sub(r"[*_`#>~|]", " ", s)
    s = re.sub(r"https?://\S+", " ", s)
    return " ".join(s.split())[:900].strip()


def _split_speech_sentences(text: str) -> list[str]:
    clean = _clean_text_for_speech(text)
    if not clean:
        return []
    raw_parts = [p.strip() for p in re.split(r"(?<=[.!؟?\n])\s+", clean) if p.strip()]
    if not raw_parts:
        return [clean]
    merged: list[str] = []
    for part in raw_parts:
        if merged and len(merged[-1]) < 28:
            merged[-1] = f"{merged[-1]} {part}"
        else:
            merged.append(part)
    return merged[:8]


class EdgeTTSWorker(QThread):
    audio_ready = Signal(str)
    error_occurred = Signal(str)

    def __init__(self, text: str, lang: str = "ar", parent=None):
        super().__init__(parent)
        from runtime_safety import retain_worker
        retain_worker(self)
        self.sentences = _split_speech_sentences(text)
        self.lang = lang
        self._cancelled = False

    def cancel(self) -> None:
        self._cancelled = True

    def run(self) -> None:
        if not self.sentences or not HAS_EDGE_TTS or self._cancelled:
            return
        try:
            os.makedirs(VOICE_DIR, exist_ok=True)
            voice = "ar-SA-HamedNeural" if self.lang == "ar" else "en-US-AriaNeural"

            async def _gen_all():
                for idx, sentence in enumerate(self.sentences):
                    if self._cancelled:
                        break
                    ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S_%f")
                    out_path = os.path.join(VOICE_DIR, f"tts_{ts}_{idx}.mp3")
                    comm = edge_tts.Communicate(sentence, voice, rate="+12%")
                    await asyncio.wait_for(comm.save(out_path), timeout=30)
                    if self._cancelled:
                        _safe_remove_file(out_path)
                        break
                    if os.path.exists(out_path) and os.path.getsize(out_path) > 0:
                        self.audio_ready.emit(out_path)
                    else:
                        _safe_remove_file(out_path)

            asyncio.run(_gen_all())
        except Exception as e:
            if not self._cancelled:
                self.error_occurred.emit(str(e))


class AudioTranscribeWorker(QThread):
    """تحويل الصوت إلى نص لمزودي OpenAI و Groq عبر Whisper."""

    transcribed = Signal(str, str)
    failed = Signal(str)

    def __init__(self, provider: str, api_key: str, audio_path: str, lang: str = "ar", parent=None):
        super().__init__(parent)
        from runtime_safety import retain_worker
        retain_worker(self)
        self.provider = provider
        self.api_key = api_key
        self.audio_path = audio_path
        self.lang = lang
        self._cancelled = False

    def cancel(self) -> None:
        self._cancelled = True

    def run(self) -> None:
        try:
            if self._cancelled:
                return
            if not HAS_REQUESTS or _HTTP_SESSION is None:
                raise RuntimeError("مكتبة requests غير متوفرة لتحويل الصوت.")
            url = (
                "https://api.openai.com/v1/audio/transcriptions"
                if self.provider == "openai"
                else "https://api.groq.com/openai/v1/audio/transcriptions"
            )
            model = "whisper-1" if self.provider == "openai" else "whisper-large-v3-turbo"
            with open(self.audio_path, "rb") as f:
                resp = _HTTP_SESSION.post(
                    url,
                    headers={"Authorization": f"Bearer {self.api_key}"},
                    files={"file": (os.path.basename(self.audio_path), f)},
                    data={"model": model, "language": "ar" if self.lang == "ar" else "en"},
                    timeout=35,
                )
            if self._cancelled:
                return
            if resp.status_code >= 400:
                raise RuntimeError(f"Whisper Error ({resp.status_code}): {resp.text[:180]}")
            txt = resp.json().get("text", "").strip()
            if not txt:
                raise RuntimeError("لم يتم التعرف على كلام واضح في التسجيل.")
            if not self._cancelled:
                self.transcribed.emit(txt, self.audio_path)
        except Exception as e:
            if not self._cancelled:
                self.failed.emit(str(e))
        finally:
            _safe_remove_file(self.audio_path)


# ==============================================================================
# 2. وحدة التحكم بالصوت والوسائط المرتبطة بـ AIChatPanel المحدّث
# ==============================================================================

class VoiceMediaController:
    """يدير تسجيل الصوت السريع، النطق المتدفق عبر edge-tts، ووضع المحادثة الحية."""

    def __init__(self, ai_panel):
        self.panel = ai_panel
        self.is_recording = False
        self.live_voice_mode = False
        self.image_gen_mode = False
        self.current_audio_path = ""
        self._live_session_token = 0

        self._tts_worker: EdgeTTSWorker | None = None
        self._tts_queue: list[str] = []
        self._current_tts_path: str | None = None
        self._transcribe_worker: AudioTranscribeWorker | None = None

        self.recorder: QMediaRecorder | None = None
        self.audio_input: QAudioInput | None = None
        self.capture_session: QMediaCaptureSession | None = None
        self.player: QMediaPlayer | None = None
        self.audio_out: QAudioOutput | None = None

        _cleanup_stale_voice_files()

        if HAS_AUDIO:
            self.player = QMediaPlayer(ai_panel)
            self.audio_out = QAudioOutput(ai_panel)
            self.audio_out.setVolume(0.95)
            self.player.setAudioOutput(self.audio_out)
            self.player.playbackStateChanged.connect(self._on_playback_state_changed)

        self._bind_panel_controls()

    def _bind_panel_controls(self) -> None:
        p = self.panel
        ar = (p.lang == "ar")

        # ربط مباشر بأزرار AIChatPanel المحدّث دون إنشاء أزرار مكررة أو ربط مزدوج
        if hasattr(p, "btn_live"):
            self.btn_live = p.btn_live
        else:
            self.btn_live = QPushButton("🗣️", p)
            self.btn_live.setObjectName("TopIconBtn")
            self.btn_live.setCheckable(True)
            self.btn_live.setFixedSize(29, 29)
            try:
                p.layout().itemAt(0).layout().insertWidget(4, self.btn_live)
            except Exception:
                pass
        if not getattr(self.btn_live, "_vm_bound", False):
            self.btn_live._vm_bound = True
            self.btn_live.clicked.connect(self.toggle_live_voice)

        if hasattr(p, "btn_mic"):
            self.btn_mic = p.btn_mic
        else:
            self.btn_mic = QPushButton("🎤", p.input_pill)
            self.btn_mic.setObjectName("PlusCircleBtn")
            self.btn_mic.setFixedSize(33, 33)
            try:
                in_h = p.input_pill.layout()
                in_h.insertWidget(in_h.count() - 1, self.btn_mic)
            except Exception:
                pass
        if not getattr(self.btn_mic, "_vm_bound", False):
            self.btn_mic._vm_bound = True
            self.btn_mic.clicked.connect(self.toggle_recording)

        if hasattr(p, "img_mode_chip") and hasattr(p, "lbl_img_mode") and hasattr(p, "btn_img_mode_off"):
            self.img_mode_chip = p.img_mode_chip
            self.lbl_img_mode = p.lbl_img_mode
            if not getattr(p.btn_img_mode_off, "_vm_bound", False):
                p.btn_img_mode_off._vm_bound = True
                p.btn_img_mode_off.clicked.connect(lambda: self.set_image_gen_mode(False))
        else:
            self.img_mode_chip = QFrame(p)
            self.img_mode_chip.setObjectName("AttachChip")
            ch_h = QHBoxLayout(self.img_mode_chip)
            ch_h.setContentsMargins(8, 3, 8, 3)
            self.lbl_img_mode = QLabel(
                "🎨 وضع إنشاء الصور مفعّل — خطط ثم اطلب رسمها" if ar else "🎨 Image Mode Active — Plan then generate",
                self.img_mode_chip,
            )
            b_off = QPushButton("✕", self.img_mode_chip)
            b_off.setFixedSize(20, 20)
            b_off.clicked.connect(lambda: self.set_image_gen_mode(False))
            ch_h.addWidget(self.lbl_img_mode, 1)
            ch_h.addWidget(b_off)
            self.img_mode_chip.hide()
            try:
                p.layout().insertWidget(p.layout().count() - 1, self.img_mode_chip)
            except Exception:
                pass

    def refresh_language(self, lang: str) -> None:
        ar = (lang == "ar")
        self.btn_live.setToolTip("التحدث المباشر بالصوت (تتكلم ويرد بصوته)" if ar else "Live Voice Chat")
        self.btn_mic.setToolTip("تسجيل رسالة صوتية وإرسالها" if ar else "Record & Send Voice")
        self.lbl_img_mode.setText(
            "🎨 وضع إنشاء الصور مفعّل — خطط ثم اطلب رسمها" if ar else "🎨 Image Mode Active — Plan then generate"
        )

    def _sync_image_mode_flag(self, enabled: bool) -> None:
        self.image_gen_mode = enabled
        self.img_mode_chip.setVisible(enabled)
        self.panel._image_gen_mode = enabled
        try:
            import ai_worker as aw_mod
            aw_mod._IMAGE_GEN_MODE_ACTIVE = enabled
        except ImportError:
            pass

    def set_image_gen_mode(self, enabled: bool) -> None:
        cfg = load_ai_config()
        pid = cfg.get("provider", "gemini")
        model = cfg.get("models", {}).get(pid, "")
        caps = detect_capabilities(
            pid,
            model,
            get_api_key(pid),
            bool(cfg.get("custom_vision_enabled", False)),
            self.panel.lang,
        )
        if enabled and not caps.get("image_gen"):
            enabled = False
            self.panel._append_bubble("error", caps.get("image_gen_reason", "المزود الحالي لا يدعم إنشاء الصور."))
        self._sync_image_mode_flag(enabled)

    def _stop_transcribe_worker(self) -> None:
        w = self._transcribe_worker
        self._transcribe_worker = None
        if w is not None:
            w.cancel()
            try:
                w.transcribed.disconnect()
                w.failed.disconnect()
            except Exception:
                pass
            if w.isRunning():
                w.quit()
                w.wait(600)

    def _stop_tts_playback(self) -> None:
        if self._tts_worker is not None:
            try:
                self._tts_worker.audio_ready.disconnect()
                self._tts_worker.error_occurred.disconnect()
            except Exception:
                pass
            self._tts_worker.cancel()
            if self._tts_worker.isRunning():
                self._tts_worker.quit()
                self._tts_worker.wait(500)
            self._tts_worker = None
        for p in self._tts_queue:
            _safe_remove_file(p)
        self._tts_queue.clear()
        if self.player:
            self.player.stop()
            self.player.setSource(QUrl())
        _safe_remove_file(self._current_tts_path)
        self._current_tts_path = None

    def _release_recorder(self) -> None:
        if self.recorder is not None:
            try:
                self.recorder.stop()
            except Exception:
                pass
            self.recorder.deleteLater()
            self.recorder = None
        if self.capture_session is not None:
            self.capture_session.deleteLater()
            self.capture_session = None
        if self.audio_input is not None:
            self.audio_input.deleteLater()
            self.audio_input = None

    def _schedule_live_recording(self, delay_ms: int = 180) -> None:
        token = self._live_session_token

        def _try_start() -> None:
            if (
                token != self._live_session_token
                or not self.live_voice_mode
                or self.is_recording
                or self._tts_worker is not None
                or self._tts_queue
                or getattr(self.panel, "_worker", None) is not None
            ):
                return
            if self.player and HAS_AUDIO and self.player.playbackState() == QMediaPlayer.PlaybackState.PlayingState:
                return
            self.start_recording()

        QTimer.singleShot(delay_ms, _try_start)

    def toggle_live_voice(self, checked: bool) -> None:
        ar = (self.panel.lang == "ar")
        self._live_session_token += 1

        if checked and not HAS_EDGE_TTS:
            self.btn_live.setChecked(False)
            self.btn_live.setStyleSheet("")
            self.live_voice_mode = False
            self.panel._append_bubble(
                "error",
                "لتفعيل الرد الصوتي البشري ثبّت المكتبة: pip install edge-tts" if ar else "Install edge-tts: pip install edge-tts",
            )
            return

        self.live_voice_mode = checked
        try:
            import ai_worker as aw_mod
            aw_mod._LIVE_VOICE_ACTIVE = checked
        except ImportError:
            pass

        if checked:
            self.btn_live.setStyleSheet("background-color: #107C41; color: #FFFFFF; border-radius: 14px;")
            if not self.is_recording:
                self.start_recording()
        else:
            self.btn_live.setStyleSheet("")
            if self.is_recording:
                self.stop_recording_and_send(send=False)
            self._stop_tts_playback()

    def toggle_recording(self) -> None:
        if self.is_recording:
            self.stop_recording_and_send(send=True)
        else:
            self.start_recording()

    def start_recording(self) -> None:
        if self.is_recording:
            return
        ar = (self.panel.lang == "ar")
        if not HAS_AUDIO or not QMediaDevices.audioInputs():
            self.panel._append_bubble("error", "🎤 لم يتم العثور على ميكروفون متصل." if ar else "🎤 No microphone detected.")
            self.live_voice_mode = False
            self._live_session_token += 1
            self.btn_live.setChecked(False)
            self.btn_live.setStyleSheet("")
            try:
                import ai_worker as aw_mod
                aw_mod._LIVE_VOICE_ACTIVE = False
            except ImportError:
                pass
            return

        self._stop_tts_playback()
        self._release_recorder()

        os.makedirs(VOICE_DIR, exist_ok=True)
        ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        self.current_audio_path = os.path.join(VOICE_DIR, f"voice_{ts}.wav")

        self.capture_session = QMediaCaptureSession(self.panel)
        self.audio_input = QAudioInput(QMediaDevices.defaultAudioInput(), self.panel)
        self.recorder = QMediaRecorder(self.panel)

        fmt = QMediaFormat(QMediaFormat.FileFormat.Wave)
        fmt.setAudioCodec(QMediaFormat.AudioCodec.Wave)
        self.recorder.setMediaFormat(fmt)
        try:
            self.recorder.setAudioSampleRate(16000)
            self.recorder.setAudioChannelCount(1)
            self.recorder.setQuality(QMediaRecorder.Quality.LowQuality)
        except Exception:
            pass

        self.recorder.setOutputLocation(QUrl.fromLocalFile(self.current_audio_path))
        self.capture_session.setAudioInput(self.audio_input)
        self.capture_session.setRecorder(self.recorder)
        self.recorder.record()

        self.is_recording = True
        self.btn_mic.setText("⏹")
        self.btn_mic.setStyleSheet("background-color: #DC2626; color: #FFFFFF; border-radius: 16px; font-weight: bold;")
        self.panel.thinking_lbl.setText("🎙️ جاري تسجيل صوتك... اضغط ⏹ للإرسال" if ar else "🎙️ Recording... Click ⏹ to send")
        self.panel.thinking_lbl.show()

    def stop_recording_and_send(self, send: bool = True) -> None:
        self.is_recording = False
        self.btn_mic.setText("🎤")
        self.btn_mic.setStyleSheet("")
        self.panel.thinking_lbl.hide()

        audio_path = self.current_audio_path
        self.current_audio_path = ""
        self._release_recorder()

        if not send:
            QTimer.singleShot(150, lambda p=audio_path: _safe_remove_file(p))
            return
        if not audio_path:
            return

        QTimer.singleShot(120, lambda p=audio_path: self._dispatch_recorded_audio(p, retries=2))

    def _dispatch_recorded_audio(self, audio_path: str, retries: int = 0) -> None:
        if (not os.path.exists(audio_path) or os.path.getsize(audio_path) < 800) and retries > 0:
            QTimer.singleShot(120, lambda p=audio_path, r=retries - 1: self._dispatch_recorded_audio(p, r))
            return

        if not os.path.exists(audio_path) or os.path.getsize(audio_path) < 800:
            _safe_remove_file(audio_path)
            self.panel._append_bubble(
                "error",
                "🎤 التسجيل الصوتي قصير جداً أو فارغ." if self.panel.lang == "ar" else "🎤 Audio too short.",
            )
            if self.live_voice_mode:
                self._schedule_live_recording(400)
            return

        cfg = load_ai_config()
        pid = cfg.get("provider", "gemini")
        api_key = get_api_key(pid)
        ar = (self.panel.lang == "ar")

        if pid == "gemini":
            prompt = self.panel.txt_input.toPlainText().strip() or (
                "استمع إلى رسالتي الصوتية بدقة وأجبني أو نفّذ المطلوب على الجدول."
                if ar else "Listen to my voice message and respond or execute on sheet."
            )
            self.panel.txt_input.clear()
            self.panel._append_bubble("user", f"🎤 {'رسالة صوتية' if ar else 'Voice message'}")
            self.panel._pending_voice_path = audio_path
            self.panel._start_chat_worker(prompt, None, None)
        elif pid in ("openai", "groq") and api_key:
            self._stop_transcribe_worker()
            self.panel._set_busy(True, "🎧 جاري فهم الصوت..." if ar else "🎧 Transcribing audio...")
            w = AudioTranscribeWorker(pid, api_key, audio_path, self.panel.lang, self.panel)
            self._transcribe_worker = w
            w.transcribed.connect(self._on_transcribed)
            w.failed.connect(self._on_transcribe_failed)
            w.finished.connect(lambda wk=w: self._on_transcribe_worker_done(wk))
            w.finished.connect(w.deleteLater)
            w.start()
        else:
            _safe_remove_file(audio_path)
            self.panel._append_bubble(
                "error",
                "🎤 إرسال الصوت مدعوم حالياً مع (Google Gemini أو OpenAI أو Groq)."
                if ar else "🎤 Voice input requires Gemini, OpenAI, or Groq.",
            )

    def _on_transcribe_worker_done(self, wk: AudioTranscribeWorker) -> None:
        if self._transcribe_worker is wk:
            self._transcribe_worker = None

    def _on_transcribed(self, text: str, _path: str) -> None:
        self.panel._set_busy(False)
        self.panel._append_bubble("user", f"🎤 {text}")
        self.panel._start_chat_worker(text, None, None)

    def _on_transcribe_failed(self, err: str) -> None:
        self.panel._set_busy(False)
        self.panel._append_bubble("error", err)
        if self.live_voice_mode:
            self._schedule_live_recording(500)

    def speak_reply(self, text: str) -> None:
        if not self.live_voice_mode or not HAS_EDGE_TTS or not self.player:
            return
        self._stop_tts_playback()
        w = EdgeTTSWorker(text, self.panel.lang, self.panel)
        self._tts_worker = w
        w.audio_ready.connect(self._enqueue_or_play_mp3)
        w.error_occurred.connect(self._on_tts_error)
        w.finished.connect(lambda wk=w: self._on_tts_worker_finished(wk))
        w.finished.connect(w.deleteLater)
        w.start()

    def _on_tts_error(self, err: str) -> None:
        logger.warning("EdgeTTS error: %s", err)
        if self.live_voice_mode:
            self._schedule_live_recording(400)

    def _enqueue_or_play_mp3(self, mp3_path: str) -> None:
        if not self.live_voice_mode or not self.player:
            _safe_remove_file(mp3_path)
            return
        if HAS_AUDIO and self.player.playbackState() == QMediaPlayer.PlaybackState.PlayingState:
            self._tts_queue.append(mp3_path)
            return
        self._play_mp3(mp3_path)

    def _play_mp3(self, mp3_path: str) -> None:
        if not self.live_voice_mode or not self.player:
            _safe_remove_file(mp3_path)
            return
        self._current_tts_path = mp3_path
        self.player.setSource(QUrl.fromLocalFile(mp3_path))
        self.player.play()

    def _on_tts_worker_finished(self, wk: EdgeTTSWorker) -> None:
        if self._tts_worker is wk:
            self._tts_worker = None
        if self.live_voice_mode and HAS_AUDIO and self.player:
            if (
                self.player.playbackState() != QMediaPlayer.PlaybackState.PlayingState
                and not self._tts_queue
                and not self.is_recording
                and getattr(self.panel, "_worker", None) is None
            ):
                self._schedule_live_recording(180)

    def _on_playback_state_changed(self, state) -> None:
        if HAS_AUDIO and state == QMediaPlayer.PlaybackState.StoppedState:
            old_path = self._current_tts_path
            self._current_tts_path = None
            if old_path:
                self.player.setSource(QUrl())
                _safe_remove_file(old_path)

            if self.live_voice_mode and self._tts_queue:
                nxt = self._tts_queue.pop(0)
                self._play_mp3(nxt)
                return

            if (
                self.live_voice_mode
                and self._tts_worker is None
                and not self.is_recording
                and getattr(self.panel, "_worker", None) is None
            ):
                self._schedule_live_recording(180)

    def shutdown(self) -> None:
        self._live_session_token += 1
        self.live_voice_mode = False
        try:
            import ai_worker as aw_mod
            aw_mod._LIVE_VOICE_ACTIVE = False
            aw_mod._IMAGE_GEN_MODE_ACTIVE = False
        except ImportError:
            pass
        if self.is_recording:
            self.stop_recording_and_send(send=False)
        else:
            self._release_recorder()
        self._stop_transcribe_worker()
        self._stop_tts_playback()


def _patch_ai_chat_panel() -> None:
    try:
        from ai_chat_panel import AIChatPanel
    except ImportError:
        return
    if getattr(AIChatPanel, "_voice_media_patched", False):
        return
    AIChatPanel._voice_media_patched = True

    orig_init = AIChatPanel.__init__
    orig_start_worker = AIChatPanel._start_chat_worker
    orig_open_plus = AIChatPanel._open_plus_menu
    orig_reply_ready = AIChatPanel._on_reply_ready
    orig_update_pill = AIChatPanel._update_model_pill
    orig_set_theme = AIChatPanel.set_theme_and_language
    orig_shutdown = AIChatPanel.shutdown_workers

    def wrapped_init(self, *args, **kwargs):
        orig_init(self, *args, **kwargs)
        self._pending_voice_path = None
        self._image_gen_mode = False
        self._voice_ctrl = VoiceMediaController(self)

    def wrapped_start_worker(self, prompt_for_ai: str, img_path: str | None, file_path: str | None = None) -> None:
        v_path = getattr(self, "_pending_voice_path", None)
        vc = getattr(self, "_voice_ctrl", None)
        if vc is not None:
            vc._sync_image_mode_flag(vc.image_gen_mode)
        try:
            orig_start_worker(self, prompt_for_ai, img_path, file_path)
            if v_path and self._worker is not None:
                if not getattr(self._worker, "voice_path", None):
                    self._worker.voice_path = v_path
                self._worker.finished.connect(lambda p=v_path: _safe_remove_file(p))
            elif v_path:
                _safe_remove_file(v_path)
        except Exception:
            _safe_remove_file(v_path)
            raise
        finally:
            self._pending_voice_path = None

    def wrapped_open_plus(self) -> None:
        orig_open_plus(self)
        popup = getattr(self, "_plus_popup", None)
        if popup is not None:
            try:
                popup.gen_image_clicked.disconnect()
            except Exception:
                pass
            vc = getattr(self, "_voice_ctrl", None)
            if vc is not None:
                popup.gen_image_clicked.connect(lambda: vc.set_image_gen_mode(not vc.image_gen_mode))

    def wrapped_reply_ready(self, raw_reply: str) -> None:
        orig_reply_ready(self, raw_reply)
        vc = getattr(self, "_voice_ctrl", None)
        if vc is not None and vc.live_voice_mode and self.history and self.history[-1].get("role") == "assistant":
            vc.speak_reply(self.history[-1].get("content", ""))

    def wrapped_update_pill(self) -> None:
        orig_update_pill(self)
        vc = getattr(self, "_voice_ctrl", None)
        if vc is not None and vc.image_gen_mode:
            cfg = load_ai_config()
            pid = cfg.get("provider", "gemini")
            caps = detect_capabilities(
                pid,
                cfg.get("models", {}).get(pid, ""),
                get_api_key(pid),
                bool(cfg.get("custom_vision_enabled", False)),
                self.lang,
            )
            if not caps.get("image_gen"):
                vc.set_image_gen_mode(False)

    def wrapped_set_theme(self, theme: str, lang: str) -> None:
        orig_set_theme(self, theme, lang)
        vc = getattr(self, "_voice_ctrl", None)
        if vc is not None:
            vc.refresh_language(lang)

    def wrapped_shutdown(self) -> None:
        vc = getattr(self, "_voice_ctrl", None)
        if vc is not None:
            vc.shutdown()
        orig_shutdown(self)

    AIChatPanel.__init__ = wrapped_init
    AIChatPanel._start_chat_worker = wrapped_start_worker
    AIChatPanel._open_plus_menu = wrapped_open_plus
    AIChatPanel._on_reply_ready = wrapped_reply_ready
    AIChatPanel._update_model_pill = wrapped_update_pill
    AIChatPanel.set_theme_and_language = wrapped_set_theme
    AIChatPanel.shutdown_workers = wrapped_shutdown


def enable_voice_and_media(editor_cls) -> None:
    """تفعيل الصوت، التحدث المباشر، ووضع الصور التفاعلي بسطرين فقط."""
    if getattr(editor_cls, "_voice_media_attached", False):
        return
    editor_cls._voice_media_attached = True
    _patch_ai_chat_panel()
