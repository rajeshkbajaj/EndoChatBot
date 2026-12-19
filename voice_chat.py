from pathlib import Path

import streamlit as st

from offline_speech import offline_speech_available, transcribe_wav, whisper_speech_available


_HTML = """
<div class="voice-composer">
    <label for="voice-question">Your question</label>
    <div class="question-row">
        <input id="voice-question" data-question type="text" autocomplete="off"
               placeholder="Ask anything..." aria-label="Your question">
        <button data-mic class="icon-button" type="button" aria-label="Start voice assistant"
                aria-pressed="false" title="Start voice assistant">
            <span aria-hidden="true">&#127908;</span>
        </button>
    </div>
    <div class="microphone-row">
        <select data-device aria-label="Microphone" title="Select microphone">
            <option value="">System default microphone</option>
        </select>
        <meter data-level min="0" max="1" value="0" aria-label="Microphone level"
               title="Microphone input level"></meter>
    </div>
    <div class="actions">
        <button data-send class="send-button" type="button">
            <span aria-hidden="true">&#10148;</span> Send typed question
        </button>
        <button data-clear type="button">Clear Chat</button>
        <button data-read class="icon-button" type="button" aria-label="Read response"
                title="Read response"><span aria-hidden="true">&#128266;</span></button>
        <button data-stop class="icon-button" type="button" aria-label="Stop reading"
                title="Stop reading"><span aria-hidden="true">&#9632;</span></button>
    </div>
    <div data-status class="voice-status" role="status" aria-live="polite"></div>
</div>
"""

_CSS = """
.voice-composer {
    color: var(--st-text-color, #242424);
    font-family: var(--st-font, sans-serif);
    width: 100%;
    min-width: 0;
}
label { display: block; font-size: 14px; margin-bottom: 6px; }
.question-row { display: flex; align-items: stretch; gap: 8px; }
.microphone-row { display: flex; align-items: center; gap: 12px; margin-top: 8px; }
select {
    flex: 1; min-width: 0; max-width: 100%; height: 32px; border-radius: 4px;
    border: 1px solid var(--st-border-color, #b9bec6);
    color: inherit; background: var(--st-secondary-background-color, #f3f5f7);
    font: inherit; font-size: 12px; padding: 4px 6px;
}
meter { flex: 0 0 80px; width: 80px; height: 12px; }
input {
    flex: 1; min-width: 0; width: 100%; box-sizing: border-box;
    border: 1px solid var(--st-border-color, #b9bec6); border-radius: 6px;
    background: var(--st-secondary-background-color, #f3f5f7);
    color: inherit; font: inherit; font-size: 16px; padding: 10px 12px;
}
input:focus-visible, button:focus-visible { outline: 2px solid #0066cc; outline-offset: 2px; }
.actions { display: flex; flex-wrap: wrap; gap: 8px; margin-top: 8px; }
button {
    min-height: 44px; box-sizing: border-box; border-radius: 6px;
    border: 1px solid var(--st-border-color, #b9bec6);
    background: var(--st-background-color, #fff); color: inherit;
    font: inherit; font-size: 14px; padding: 8px 12px; cursor: pointer;
}
button:hover:not(:disabled) { border-color: #0066cc; }
button:disabled { opacity: 0.5; cursor: not-allowed; }
.icon-button { flex: 0 0 44px; width: 44px; padding: 0; font-size: 20px; }
.icon-button[aria-pressed="true"] { background: #e5f4eb; color: #166b3b; border-color: #21854b; }
.send-button { flex: 1; background: #0066cc; color: white; border-color: #0066cc; }
.voice-status { min-height: 22px; margin-top: 6px; font-size: 13px; overflow-wrap: anywhere; }
.voice-status[data-error="true"] { color: #c43131; }
@media (max-width: 360px) {
    .actions { gap: 6px; }
    button { padding-left: 8px; padding-right: 8px; }
}
"""

_voice_composer = st.components.v2.component(
    "endoscopy_voice_composer",
    html=_HTML,
    css=_CSS,
    js=Path(__file__).with_suffix(".js").read_text(encoding="utf-8"),
)


def _clear_chat_before_rerun():
    st.session_state["chat_history"] = []
    st.session_state["last_analysis_profile"] = None
    st.session_state["_voice_transcription"] = None


def render_voice_composer(latest_response="", revision=0):
    offline = offline_speech_available()
    result = _voice_composer(
        key="voice_question_composer",
        data={
            "response": latest_response or "",
            "revision": revision,
            "offline": offline,
            "speech_engine": "whisper" if whisper_speech_available() else "windows" if offline else "browser",
            "transcription": st.session_state.get("_voice_transcription"),
        },
        on_submit_change=lambda: None,
        on_clear_change=_clear_chat_before_rerun,
        on_audio_change=lambda: None,
    )
    recording = getattr(result, "audio", None)
    if isinstance(recording, dict):
        audio_id = recording.get("id")
        wav = recording.get("wav")
        if (
            isinstance(audio_id, str) and audio_id
            and isinstance(wav, str)
            and audio_id != st.session_state.get("_voice_last_audio_id")
        ):
            st.session_state["_voice_last_audio_id"] = audio_id
            try:
                text = transcribe_wav(wav)
                transcription = {"id": audio_id, "text": text, "error": ""}
            except (ValueError, RuntimeError, OSError):
                transcription = {
                    "id": audio_id,
                    "text": "",
                    "error": "Offline speech could not transcribe this recording. Please try again.",
                }
            st.session_state["_voice_transcription"] = transcription
            st.rerun()
    question = ""
    submission = result.submit
    if isinstance(submission, dict):
        event_id = submission.get("id")
        value = submission.get("question")
        if (
            isinstance(event_id, str) and event_id
            and isinstance(value, str)
            and event_id != st.session_state.get("_voice_last_submit_id")
        ):
            st.session_state["_voice_last_submit_id"] = event_id
            question = value.strip()
    clear_id = result.get("clear")
    clear = (
        isinstance(clear_id, str) and bool(clear_id)
        and clear_id != st.session_state.get("_voice_last_clear_id")
    )
    if clear:
        st.session_state["_voice_last_clear_id"] = clear_id
    return question, clear