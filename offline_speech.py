import base64
import io
import importlib.util
import json
import os
from pathlib import Path
import shutil
import subprocess
import wave
from functools import lru_cache


WHISPER_MODEL_DIR = Path(__file__).resolve().parent / ".cache" / "speech_models" / "base.en"


def whisper_speech_available():
    return (
        importlib.util.find_spec("faster_whisper") is not None
        and (WHISPER_MODEL_DIR / "model.bin").is_file()
    )


@lru_cache(maxsize=1)
def _whisper_model():
    from faster_whisper import WhisperModel

    return WhisperModel(
        str(WHISPER_MODEL_DIR), device="cpu", compute_type="int8", cpu_threads=4,
        local_files_only=True,
    )


def _transcribe_with_whisper(audio):
    segments, _ = _whisper_model().transcribe(
        io.BytesIO(audio),
        language="en",
        beam_size=5,
        condition_on_previous_text=False,
        vad_filter=True,
        vad_parameters={"threshold": 0.35, "min_silence_duration_ms": 700},
        initial_prompt="Medtronic, ManoScan, ManoView, Hugo RAS, endoscopy.",
    )
    return " ".join(segment.text.strip() for segment in segments).strip()


_RECOGNIZE_SCRIPT = r"""
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
Add-Type -AssemblyName System.Speech
$audio = [Convert]::FromBase64String([Console]::In.ReadToEnd())
$stream = [System.IO.MemoryStream]::new($audio, $false)
$engine = [System.Speech.Recognition.SpeechRecognitionEngine]::new(
    [System.Globalization.CultureInfo]::GetCultureInfo('en-US'))
try {
    $engine.LoadGrammar([System.Speech.Recognition.DictationGrammar]::new())
    $commands = [System.Speech.Recognition.Choices]::new()
    $commands.Add([string[]]@('send to GPT', 'send to G P T', 'read it',
        'read the response', 'read the answer', 'stop listening'))
    $builder = [System.Speech.Recognition.GrammarBuilder]::new($commands)
    $builder.Culture = [System.Globalization.CultureInfo]::GetCultureInfo('en-US')
    $grammar = [System.Speech.Recognition.Grammar]::new($builder)
    $grammar.Name = 'voice-commands'
    $grammar.Priority = 10
    $engine.LoadGrammar($grammar)
    $engine.SetInputToWaveStream($stream)
    $engine.InitialSilenceTimeout = [TimeSpan]::FromSeconds(2)
    $engine.EndSilenceTimeout = [TimeSpan]::FromMilliseconds(500)
    $texts = [System.Collections.Generic.List[string]]::new()
    while ($true) {
        try {
            $result = $engine.Recognize()
        } catch {
            if ($_.Exception.InnerException -is [System.InvalidOperationException] -and
                $stream.Position -ge $stream.Length) { break }
            throw
        }
        if ($null -eq $result) { break }
        if ($result.Confidence -ge 0.3) {
            $texts.Add($result.Text)
        }
    }
    @{text = ($texts -join ' ')} | ConvertTo-Json -Compress
} finally {
    $engine.Dispose()
    $stream.Dispose()
}
"""


def _powershell(script, **kwargs):
    executable = shutil.which("powershell.exe")
    if not executable:
        raise RuntimeError("Windows PowerShell is required for offline speech recognition.")
    encoded = base64.b64encode(script.encode("utf-16-le")).decode("ascii")
    return subprocess.run(
        [executable, "-NoProfile", "-NonInteractive", "-EncodedCommand", encoded],
        capture_output=True,
        text=True,
        encoding="utf-8",
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        **kwargs,
    )


@lru_cache(maxsize=1)
def offline_speech_available():
    if whisper_speech_available():
        return True
    if os.name != "nt":
        return False
    try:
        result = _powershell(
            "Add-Type -AssemblyName System.Speech; "
            "[System.Speech.Recognition.SpeechRecognitionEngine]::InstalledRecognizers() "
            "| Where-Object { $_.Culture.Name -eq 'en-US' } "
            "| ForEach-Object { 'available' }",
            timeout=10,
        )
        return result.returncode == 0 and "available" in result.stdout
    except (OSError, RuntimeError, subprocess.TimeoutExpired):
        return False


def transcribe_wav(audio_base64, *, engine="auto"):
    if not isinstance(audio_base64, str) or len(audio_base64) > 2_000_000:
        raise ValueError("The speech recording is too large.")
    try:
        audio = base64.b64decode(audio_base64, validate=True)
        with wave.open(io.BytesIO(audio), "rb") as recording:
            if (
                recording.getnchannels() != 1
                or recording.getsampwidth() != 2
                or recording.getframerate() not in (16000, 44100, 48000)
                or recording.getnframes() > recording.getframerate() * 16
            ):
                raise ValueError("Use a mono PCM recording of at most 16 seconds.")
    except (ValueError, wave.Error, EOFError) as error:
        raise ValueError("Invalid speech recording. Please try the microphone again.") from error
    if engine != "windows" and whisper_speech_available():
        try:
            return _transcribe_with_whisper(audio)
        except Exception as error:
            raise RuntimeError("Local Whisper could not transcribe this recording. Please try again.") from error
    if not offline_speech_available():
        raise RuntimeError("An English Windows speech recognizer is not installed on the app server.")
    try:
        result = _powershell(_RECOGNIZE_SCRIPT, input=audio_base64, timeout=30)
    except subprocess.TimeoutExpired as error:
        raise RuntimeError("Offline speech recognition timed out. Please try a shorter sentence.") from error
    if result.returncode != 0:
        raise RuntimeError("Windows could not transcribe this recording. Please try again.")
    try:
        return str(json.loads(result.stdout)["text"]).strip()
    except (ValueError, KeyError, TypeError) as error:
        raise RuntimeError("Windows returned an invalid speech result. Please try again.") from error