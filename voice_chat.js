export function parseVoiceText(transcript) {
    const text = transcript.trim();
    const command = text.toLowerCase().replace(/[.!?,]+$/g, "").trim();
    if (/^(read it|read (the )?(answer|response))$/.test(command)) {
        return { action: "read", text: "" };
    }
    if (command === "stop listening") {
        return { action: "stop", text: "" };
    }
    const send = /(?:^|[\s,;.!?])(?:send|sent)\s+to\s+g[\s.]*p[\s.]*t[\s.!?,]*$/i.exec(text);
    if (send) {
        return { action: "submit", text: text.slice(0, send.index).trim() };
    }
    return { action: "dictate", text };
}

export function speechChunks(text, limit = 200) {
    const plain = text
        .replace(/\[([^\]]+)\]\([^)]+\)/g, "$1")
        .replace(/<[^>]*>/g, " ")
        .replace(/[`#*_~|]/g, " ")
        .replace(/\s+/g, " ")
        .trim();
    const chunks = [];
    let chunk = "";
    for (const word of plain.split(" ")) {
        if (chunk && chunk.length + word.length + 1 > limit) {
            chunks.push(chunk);
            chunk = "";
        }
        chunk += (chunk ? " " : "") + word;
    }
    if (chunk) chunks.push(chunk);
    return chunks;
}

export function encodeWav(frames, sampleRate) {
    const samples = frames.reduce((total, frame) => total + frame.length, 0);
    const bytes = new ArrayBuffer(44 + samples * 2);
    const view = new DataView(bytes);
    const writeText = (offset, text) => {
        for (let index = 0; index < text.length; index += 1) {
            view.setUint8(offset + index, text.charCodeAt(index));
        }
    };
    writeText(0, "RIFF");
    view.setUint32(4, bytes.byteLength - 8, true);
    writeText(8, "WAVEfmt ");
    view.setUint32(16, 16, true);
    view.setUint16(20, 1, true);
    view.setUint16(22, 1, true);
    view.setUint32(24, sampleRate, true);
    view.setUint32(28, sampleRate * 2, true);
    view.setUint16(32, 2, true);
    view.setUint16(34, 16, true);
    writeText(36, "data");
    view.setUint32(40, samples * 2, true);
    let offset = 44;
    for (const frame of frames) {
        for (const sample of frame) {
            const clipped = Math.max(-1, Math.min(1, sample));
            view.setInt16(offset, clipped * (clipped < 0 ? 32768 : 32767), true);
            offset += 2;
        }
    }
    const encoded = new Uint8Array(bytes);
    let binary = "";
    for (let start = 0; start < encoded.length; start += 8192) {
        binary += String.fromCharCode(...encoded.subarray(start, start + 8192));
    }
    return btoa(binary);
}

export async function createOfflineRecorder(onAudio, { deviceId = "", onLevel = () => {} } = {}) {
    const stream = await navigator.mediaDevices.getUserMedia({
        audio: {
            channelCount: 1, echoCancellation: true, noiseSuppression: true, autoGainControl: true,
            ...(deviceId ? { deviceId: { exact: deviceId } } : {}),
        },
    });
    let context;
    let moduleUrl;
    try {
        context = new AudioContext({ sampleRate: 16000 });
        moduleUrl = URL.createObjectURL(new Blob([`
            class EndoscopyPCM extends AudioWorkletProcessor {
                process(inputs) {
                    const samples = inputs[0]?.[0];
                    if (samples) this.port.postMessage(samples.slice());
                    return true;
                }
            }
            registerProcessor("endoscopy-pcm", EndoscopyPCM);
        `], { type: "text/javascript" }));
        await context.audioWorklet.addModule(moduleUrl);
        const source = context.createMediaStreamSource(stream);
        const processor = new AudioWorkletNode(context, "endoscopy-pcm");
        const silent = context.createGain();
        silent.gain.value = 0;
        source.connect(processor).connect(silent).connect(context.destination);
        let paused = false;
        let frames = [];
        let prefix = [];
        let samples = 0;
        let quiet = 0;
        let levelFrames = 0;
        processor.port.onmessage = (event) => {
            if (paused) return;
            const frame = event.data;
            const energy = Math.sqrt(frame.reduce((sum, value) => sum + value * value, 0) / frame.length);
            levelFrames += 1;
            if (levelFrames % 16 === 0) onLevel(Math.min(1, energy * 8));
            if (!frames.length) {
                prefix.push(frame);
                if (prefix.length > 64) prefix.shift();
                if (energy < 0.004) return;
                frames = prefix;
                prefix = [];
                samples = frames.reduce((total, item) => total + item.length, 0);
            } else {
                frames.push(frame);
                samples += frame.length;
            }
            quiet = energy < 0.004 ? quiet + frame.length : 0;
            if (quiet >= context.sampleRate * 1.2 || samples >= context.sampleRate * 12) {
                onAudio(encodeWav(frames, context.sampleRate));
                frames = [];
                samples = quiet = 0;
            }
        };
        await context.resume();
        return {
            pause() { paused = true; frames = []; prefix = []; samples = quiet = 0; onLevel(0); },
            resume() { paused = false; },
            stop() {
                paused = true;
                onLevel(0);
                processor.port.onmessage = null;
                source.disconnect();
                processor.disconnect();
                silent.disconnect();
                stream.getTracks().forEach(track => track.stop());
                context.close();
                URL.revokeObjectURL(moduleUrl);
            },
        };
    } catch (error) {
        stream.getTracks().forEach(track => track.stop());
        if (context) await context.close();
        if (moduleUrl) URL.revokeObjectURL(moduleUrl);
        throw error;
    }
}

export default function renderVoiceChat(component) {
    const { parentElement, data, setTriggerValue } = component;
    const input = parentElement.querySelector("[data-question]");
    const mic = parentElement.querySelector("[data-mic]");
    const send = parentElement.querySelector("[data-send]");
    const read = parentElement.querySelector("[data-read]");
    const stop = parentElement.querySelector("[data-stop]");
    const clear = parentElement.querySelector("[data-clear]");
    const status = parentElement.querySelector("[data-status]");
    const devices = parentElement.querySelector("[data-device]");
    const level = parentElement.querySelector("[data-level]");
    const Recognition = window.SpeechRecognition || window.webkitSpeechRecognition;
    const synthesis = window.speechSynthesis;
    const offline = Boolean(data.offline);
    const listeningStatus = data.speech_engine === "whisper" ? "Listening (offline, Whisper)..." : "Listening (offline)...";
    const state = window.__medtronicEndoscopyVoiceState || {
        draft: "", enabled: false, busy: false, revision: data.revision,
        speechRun: 0, speaking: false, voiceAutoMode: false,
    };
    window.__medtronicEndoscopyVoiceState = state;
    clearTimeout(state.removalTimer);
    state.audioQueue ??= [];
    state.voiceAutoMode ??= false;
    if (state.revision !== data.revision) {
        state.busy = false;
        state.revision = data.revision;
    }
    let disposed = false;
    let listening = false;
    let restartTimer;
    const recognition = !offline && Recognition ? new Recognition() : null;
    input.value = state.draft;

    function showStatus(message, error = false) {
        status.textContent = message;
        status.dataset.error = String(error);
    }

    function updateControls() {
        mic.disabled = !window.isSecureContext || (offline
            ? !navigator.mediaDevices?.getUserMedia || !window.AudioWorkletNode
            : !recognition);
        mic.setAttribute("aria-pressed", String(state.enabled));
        mic.setAttribute("aria-label", state.enabled ? "Stop listening" : "Start voice assistant");
        mic.title = state.enabled ? "Stop listening" : offline
            ? `Start voice assistant (${data.speech_engine === "whisper" ? "Whisper" : "Windows"} offline speech)`
            : "Start voice assistant (browser speech service)";
        send.disabled = state.busy;
        input.disabled = state.busy;
        clear.disabled = state.busy;
        read.disabled = !synthesis || !data.response || state.busy;
        stop.disabled = !state.speaking;
    }

    function startListening() {
        if (disposed || !state.enabled || state.speaking) return;
        if (offline) {
            if (state.busy) return;
            if (state.recorder) {
                state.recorder.resume();
                showStatus(listeningStatus);
            } else if (!state.recorderStarting) {
                state.recorderStarting = true;
                createOfflineRecorder(audio => state.receiveAudio?.(audio), {
                    deviceId: state.deviceId || "", onLevel: value => state.updateLevel?.(value),
                }).then(recorder => {
                    state.recorderStarting = false;
                    if (!state.enabled) { recorder.stop(); return; }
                    state.recorder = recorder;
                    state.refreshDevices?.();
                    state.offlineReady?.();
                }).catch(error => {
                    state.recorderStarting = false;
                    state.offlineError?.(error);
                });
            }
            return;
        }
        if (!recognition || listening) return;
        try {
            recognition.start();
        } catch (error) {
            if (error.name !== "InvalidStateError") {
                state.enabled = false;
                showStatus("Could not start the microphone. Check browser permissions.", true);
                updateControls();
            }
        }
    }

    function cancelSpeech(resume = true) {
        state.speechRun += 1;
        const wasSpeaking = state.speaking;
        state.speaking = false;
        if (synthesis && wasSpeaking) synthesis.cancel();
        updateControls();
        if (resume && !disposed) startListening();
    }

    function speak(text) {
        cancelSpeech(false);
        if (!synthesis) {
            showStatus("Speech playback is not supported in this browser.", true);
            startListening();
            return;
        }
        const chunks = speechChunks(text);
        if (!chunks.length) {
            showStatus("There is no response to read yet.");
            return;
        }
        state.speaking = true;
        state.recorder?.pause();
        const run = state.speechRun;
        if (recognition && listening) recognition.abort();
        listening = false;
        showStatus("Speaking...");
        updateControls();
        function next(index) {
            if (disposed || run !== state.speechRun) return;
            if (index === chunks.length) {
                state.speaking = false;
                showStatus(state.enabled ? "Listening..." : "Ready");
                updateControls();
                startListening();
                return;
            }
            const utterance = new SpeechSynthesisUtterance(chunks[index]);
            utterance.lang = "en-US";
            utterance.rate = 1;
            utterance.onend = () => next(index + 1);
            utterance.onerror = () => {
                if (disposed || run !== state.speechRun) return;
                cancelSpeech();
                showStatus("Playback stopped. Try Read response again.", true);
            };
            synthesis.speak(utterance);
        }
        next(0);
    }

    function submit() {
        if (state.busy) return;
        const question = state.draft.trim();
        if (!question) {
            showStatus("Enter or dictate a question first.", true);
            return;
        }
        state.busy = true;
        state.recorder?.pause();
        state.pendingAudio = null;
        state.audioQueue = [];
        state.draft = "";
        input.value = "";
        showStatus("Waiting for GPT...");
        updateControls();
        setTriggerValue("submit", { id: crypto.randomUUID(), question });
    }

    function processTranscript(transcript) {
        const event = parseVoiceText(transcript);
        if (event.action === "read") {
            if (state.busy) showStatus("Waiting for GPT...");
            else if (data.response) speak(data.response);
            else showStatus("There is no response to read yet.");
            return;
        }
        if (event.action === "stop") {
            state.enabled = false;
            stopRecording();
            recognition?.abort();
            showStatus("Microphone off");
            updateControls();
            return;
        }
        if (state.busy) return;
        if (event.text) {
            state.draft = [state.draft.trim(), event.text].filter(Boolean).join(" ");
        }
        input.value = state.draft;
        if (event.action === "submit") {
            submit();
        } else if (event.action === "dictate" && state.voiceAutoMode && state.draft.trim()) {
            submit();
        }
    }

    function stopRecording() {
        state.recorder?.stop();
        state.recorder = null;
        state.pendingAudio = null;
        state.audioQueue = [];
    }

    function pumpAudio() {
        if (disposed || !state.enabled || state.speaking || state.busy || state.pendingAudio) return;
        const recording = state.audioQueue.shift();
        if (!recording) return;
        state.pendingAudio = recording.id;
        showStatus("Transcribing locally...");
        setTriggerValue("audio", recording);
    }

    state.receiveAudio = (wav) => {
        if (disposed || !state.enabled || state.speaking || state.busy) return;
        if (state.audioQueue.length >= 4) {
            showStatus("Speech is arriving too quickly. Pause briefly between sentences.", true);
            return;
        }
        state.audioQueue.push({ id: crypto.randomUUID(), wav });
        pumpAudio();
    };
    state.offlineReady = () => { if (!disposed) startListening(); };
    state.updateLevel = value => { if (!disposed && level) level.value = value; };
    async function refreshDevices() {
        if (!devices || !navigator.mediaDevices?.enumerateDevices) return;
        try {
            const microphones = (await navigator.mediaDevices.enumerateDevices())
                .filter(device => device.kind === "audioinput" && device.deviceId);
            if (disposed) return;
            devices.replaceChildren(new Option("System default microphone", ""));
            microphones.forEach((device, index) => devices.add(new Option(
                device.label || `Microphone ${index + 1}`, device.deviceId,
            )));
            devices.value = state.deviceId || "";
        } catch { devices.title = "Microphone selection is unavailable in this browser."; }
    }
    state.refreshDevices = refreshDevices;
    if (devices) {
        devices.onchange = () => {
            state.deviceId = devices.value;
            stopRecording();
            if (state.enabled) startListening();
        };
        refreshDevices();
    }
    state.offlineError = (error) => {
        if (disposed) return;
        state.enabled = false;
        stopRecording();
        showStatus(error.name === "NotAllowedError"
            ? "Microphone access denied. Allow microphone access in your browser's site settings."
            : "Could not record audio. Check your microphone and browser permissions.", true);
        updateControls();
    };

    input.oninput = () => { state.draft = input.value; };
    input.onkeydown = (event) => {
        if (event.key === "Enter" && !event.isComposing) {
            event.preventDefault();
            submit();
        }
    };
    send.onclick = () => submit();
    read.onclick = () => speak(data.response || "");
    stop.onclick = () => {
        cancelSpeech();
        showStatus(state.enabled ? "Listening..." : "Playback stopped");
    };
    clear.onclick = () => {
        state.enabled = false;
        stopRecording();
        cancelSpeech(false);
        if (recognition) recognition.abort();
        state.draft = "";
        input.value = "";
        showStatus("Ready");
        updateControls();
        setTriggerValue("clear", crypto.randomUUID());
    };
    mic.onclick = () => {
        state.enabled = !state.enabled;
        state.voiceAutoMode = state.enabled;
        if (state.enabled) {
            speak("Welcome to Medtronic Endoscopy Chatbot, how can I help you?");
        } else {
            cancelSpeech(false);
            stopRecording();
            recognition?.abort();
            showStatus("Microphone off");
        }
        updateControls();
    };

    if (recognition) {
        recognition.lang = "en-US";
        recognition.continuous = true;
        recognition.interimResults = true;
        recognition.onstart = () => {
            if (disposed || !state.enabled || state.speaking) {
                recognition.abort();
                return;
            }
            listening = true;
            showStatus(state.busy ? "Waiting for GPT..." : "Listening...");
        };
        recognition.onresult = (event) => {
            if (disposed || !listening || state.speaking || !state.enabled) return;
            let interim = "";
            const final = [];
            for (let index = event.resultIndex; index < event.results.length; index += 1) {
                const result = event.results[index];
                if (result.isFinal) final.push(result[0].transcript);
                else interim += result[0].transcript;
            }
            if (final.length) processTranscript(final.join(" "));
            if (interim && !state.busy && !state.speaking) {
                input.value = [state.draft, interim].filter(Boolean).join(" ");
            }
        };
        recognition.onerror = (event) => {
            if (disposed || event.error === "aborted" || event.error === "no-speech") return;
            state.enabled = false;
            const errors = {
                "not-allowed": "Microphone access denied. Allow microphone access in your browser's site settings.",
                "service-not-allowed": "Speech recognition is blocked by your browser or organization.",
                "audio-capture": "No microphone is available. Check your input device.",
                "network": "The browser speech service could not connect. Check your network or VPN.",
            };
            showStatus(errors[event.error] || "Speech recognition failed. Try the microphone again.", true);
            updateControls();
        };
        recognition.onend = () => {
            listening = false;
            input.value = state.draft;
            if (!disposed && state.enabled && !state.speaking) {
                restartTimer = setTimeout(startListening, 250);
            }
        };
    }

    updateControls();
    if (!window.isSecureContext) {
        showStatus("Microphone access requires HTTPS or localhost. You can still type a question.", true);
    } else if (!offline && !recognition) {
        showStatus("Voice input is unavailable in this browser. Open this app in Edge or Chrome.", true);
    } else {
        showStatus(state.busy ? "Waiting for GPT..." : "Ready");
        if (state.enabled) startListening();
    }
    const transcription = data.transcription;
    if (transcription && transcription.id === state.pendingAudio) {
        state.pendingAudio = null;
        if (transcription.error) showStatus(transcription.error, true);
        else if (state.enabled && !state.busy) {
            if (transcription.text) processTranscript(transcription.text);
            else showStatus("No speech recognized. Please repeat the sentence.");
        }
    }
    pumpAudio();

    return () => {
        disposed = true;
        clearTimeout(restartTimer);
        if (recognition) {
            recognition.onend = null;
            recognition.onresult = null;
            recognition.onerror = null;
            recognition.onstart = null;
            recognition.abort();
        }
        cancelSpeech(false);
        if (offline) {
            state.receiveAudio = state.offlineReady = state.offlineError = state.updateLevel = state.refreshDevices = null;
            state.removalTimer = setTimeout(() => {
                if (state.receiveAudio) return;
                state.enabled = false;
                stopRecording();
            }, 1000);
        }
        input.oninput = input.onkeydown = null;
        if (devices) devices.onchange = null;
        mic.onclick = send.onclick = read.onclick = stop.onclick = clear.onclick = null;
    };
}