"""本地 TTS（离线）播报：用于录入后的语音确认。"""
from __future__ import annotations

import os
import queue
import subprocess
import threading
from typing import Optional


class LocalTTS:
    """异步本地播报器。

    优先使用 pyttsx3（跨平台离线），失败时回落到系统命令：
    - Windows: PowerShell + System.Speech
    - macOS: say
    - Linux: espeak
    """

    def __init__(self, cfg: Optional[dict] = None):
        self.cfg = cfg or {}
        self._queue: "queue.Queue[Optional[str]]" = queue.Queue(maxsize=32)
        self._thread: Optional[threading.Thread] = None
        self._stop = threading.Event()
        self._warned = False

    def update_config(self, cfg: dict) -> None:
        self.cfg = cfg

    def speak(self, text: Optional[str]) -> None:
        if not text:
            return
        if not self.cfg.get("tts_enabled", True):
            return
        msg = " ".join(str(text).split())
        if not msg:
            return
        self._ensure_thread()
        try:
            self._queue.put_nowait(msg)
        except queue.Full:
            try:
                _ = self._queue.get_nowait()
            except queue.Empty:
                pass
            try:
                self._queue.put_nowait(msg)
            except queue.Full:
                pass

    def close(self) -> None:
        self._stop.set()
        if self._thread and self._thread.is_alive():
            try:
                self._queue.put_nowait(None)
            except queue.Full:
                pass
            self._thread.join(timeout=1.0)

    def _ensure_thread(self) -> None:
        if self._thread and self._thread.is_alive():
            return
        self._thread = threading.Thread(target=self._worker,
                                        name="tts-worker", daemon=True)
        self._thread.start()

    def _worker(self) -> None:
        pyttsx_engine = None if os.name == "nt" else self._try_init_pyttsx3()
        while not self._stop.is_set():
            try:
                text = self._queue.get(timeout=0.25)
            except queue.Empty:
                continue
            if text is None:
                break

            # Windows 上优先走 SAPI（pywin32），比 pyttsx3 在长时会话更稳定。
            if os.name == "nt":
                if self._speak_windows_native(text):
                    continue

            if pyttsx_engine is not None:
                try:
                    pyttsx_engine.say(text)
                    pyttsx_engine.runAndWait()
                    continue
                except Exception:
                    pyttsx_engine = self._try_init_pyttsx3()
                    if pyttsx_engine is not None:
                        try:
                            pyttsx_engine.say(text)
                            pyttsx_engine.runAndWait()
                            continue
                        except Exception:
                            pyttsx_engine = None

            self._speak_with_system(text)

    def _try_init_pyttsx3(self):
        try:
            import pyttsx3
            engine = pyttsx3.init()
            rate = int(self.cfg.get("tts_rate", 0) or 0)
            if rate:
                engine.setProperty("rate", rate)
            return engine
        except Exception:
            return None

    def _speak_windows_native(self, text: str) -> bool:
        """Windows 优先使用 SAPI 本地播报。"""
        if os.name != "nt":
            return False
        try:
            import win32com.client
            speaker = win32com.client.Dispatch("SAPI.SpVoice")
            rate = int(self.cfg.get("tts_rate", 0) or 0)
            if rate:
                speaker.Rate = max(-10, min(10, rate))
            speaker.Speak(text)
            return True
        except Exception:
            return False

    def _speak_with_system(self, text: str) -> None:
        try:
            if os.name == "nt":
                cmd = (
                    "Add-Type -AssemblyName System.Speech;"
                    "$s=New-Object System.Speech.Synthesis.SpeechSynthesizer;"
                    "$s.Speak([Console]::In.ReadToEnd())"
                )
                subprocess.run(["powershell", "-NoProfile", "-Command", cmd],
                               input=text, text=True, check=False,
                               stdout=subprocess.DEVNULL,
                               stderr=subprocess.DEVNULL)
                return
            if sys_platform() == "darwin":
                subprocess.run(["say", text], check=False,
                               stdout=subprocess.DEVNULL,
                               stderr=subprocess.DEVNULL)
                return
            subprocess.run(["espeak", text], check=False,
                           stdout=subprocess.DEVNULL,
                           stderr=subprocess.DEVNULL)
        except Exception:
            if not self._warned:
                self._warned = True
                print("[tts] 播报失败：请安装 pyttsx3 或可用系统 TTS", flush=True)


def sys_platform() -> str:
    try:
        import sys
        return sys.platform
    except Exception:
        return ""


