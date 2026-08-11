/**
 * In-pane dictation (DICT-3, DICT-6, DICT-7).
 *
 * Recording never starts without the caller having put a visible indicator on
 * screen; `onState` fires before the first byte is captured so the UI cannot
 * lag the microphone. Escape cancels and discards — `stop({ cancel: true })`
 * never emits text.
 */
import { openMicrophone } from "./permission.ts";
import { sttAdapter, type SttStream } from "./providers.ts";

export type DictationState = "idle" | "recording" | "transcribing";

export interface DictationHandlers {
  /** Editable text to show in place, replaced by the next interim or final. */
  onInterim(text: string): void;
  /** Text to commit into the composer. */
  onFinal(text: string): void;
  onState(state: DictationState): void;
  onError(message: string): void;
  /** 0..1, for the level indicator. */
  onLevel?(level: number): void;
}

const STREAM_TIMESLICE_MS = 250;

export class Dictation {
  #recorder: MediaRecorder | null = null;
  #stream: MediaStream | null = null;
  #remote: SttStream | null = null;
  #chunks: Blob[] = [];
  #abort: AbortController | null = null;
  #meter: number | null = null;
  #state: DictationState = "idle";

  readonly #handlers: DictationHandlers;

  constructor(handlers: DictationHandlers) {
    this.#handlers = handlers;
  }

  get state(): DictationState {
    return this.#state;
  }

  get recording(): boolean {
    return this.#state === "recording";
  }

  #setState(state: DictationState): void {
    this.#state = state;
    this.#handlers.onState(state);
  }

  async start(): Promise<void> {
    if (this.#state !== "idle") return;
    const adapter = sttAdapter();
    if (!adapter) {
      this.#handlers.onError(
        "No speech-to-text provider is configured. Settings → Provider → Speech to text. " +
          "Windows Voice typing and macOS Dictation work in the message box without any of this."
      );
      return;
    }

    let stream: MediaStream;
    try {
      stream = await openMicrophone();
    } catch (err) {
      this.#handlers.onError(err instanceof Error ? err.message : String(err));
      return;
    }

    this.#stream = stream;
    this.#chunks = [];
    this.#abort = new AbortController();
    this.#setState("recording");
    this.#startMeter(stream);

    const mimeType = pickMimeType();
    try {
      this.#recorder = new MediaRecorder(stream, mimeType ? { mimeType } : undefined);
    } catch (err) {
      this.#teardown();
      this.#handlers.onError(`This webview cannot record audio: ${err instanceof Error ? err.message : String(err)}`);
      return;
    }

    if (adapter.supportsInterim && adapter.openStream) {
      try {
        this.#remote = await adapter.openStream({
          onInterim: (text) => this.#handlers.onInterim(text),
          onFinal: (text) => this.#handlers.onFinal(text),
          onError: (message) => this.#handlers.onError(message),
        });
      } catch (err) {
        // Fall back to batch rather than dropping the recording entirely.
        this.#remote = null;
        console.warn("streaming transcription unavailable, falling back to batch", err);
      }
    }

    this.#recorder.ondataavailable = (event) => {
      if (!event.data.size) return;
      if (this.#remote) this.#remote.send(event.data);
      else this.#chunks.push(event.data);
    };

    this.#recorder.start(this.#remote ? STREAM_TIMESLICE_MS : undefined);
  }

  /** Stops recording. With `cancel`, nothing is transcribed and nothing is emitted. */
  async stop(opts: { cancel?: boolean } = {}): Promise<void> {
    if (this.#state === "idle") return;
    const recorder = this.#recorder;
    const remote = this.#remote;
    const adapter = sttAdapter();

    const stopped = recorder
      ? new Promise<void>((resolve) => {
          recorder.addEventListener("stop", () => resolve(), { once: true });
          if (recorder.state !== "inactive") recorder.stop();
          else resolve();
        })
      : Promise.resolve();

    await stopped;
    this.#stopMeter();
    this.#stream?.getTracks().forEach((t) => t.stop());

    if (opts.cancel) {
      this.#abort?.abort();
      await remote?.close().catch(() => undefined);
      this.#teardown();
      this.#setState("idle");
      return;
    }

    if (remote) {
      await remote.close().catch(() => undefined);
      this.#teardown();
      this.#setState("idle");
      return;
    }

    const chunks = this.#chunks;
    this.#teardown();

    if (!chunks.length || !adapter) {
      this.#setState("idle");
      return;
    }

    this.#setState("transcribing");
    try {
      const blob = new Blob(chunks, { type: chunks[0].type || "audio/webm" });
      const text = await adapter.transcribe(blob, this.#abort?.signal ?? new AbortController().signal);
      if (text.trim()) this.#handlers.onFinal(text.trim());
      else this.#handlers.onError("Nothing was recognised in that recording.");
    } catch (err) {
      this.#handlers.onError(err instanceof Error ? err.message : String(err));
    } finally {
      this.#setState("idle");
    }
  }

  #startMeter(stream: MediaStream): void {
    if (!this.#handlers.onLevel) return;
    try {
      const audio = new AudioContext();
      const source = audio.createMediaStreamSource(stream);
      const analyser = audio.createAnalyser();
      analyser.fftSize = 512;
      source.connect(analyser);
      const data = new Uint8Array(analyser.frequencyBinCount);

      const tick = () => {
        analyser.getByteTimeDomainData(data);
        let peak = 0;
        for (const v of data) peak = Math.max(peak, Math.abs(v - 128) / 128);
        this.#handlers.onLevel!(peak);
        this.#meter = requestAnimationFrame(tick);
      };
      this.#meter = requestAnimationFrame(tick);
      this.#audio = audio;
    } catch {
      /* no AudioContext in this webview; the indicator falls back to a static dot */
    }
  }

  #audio: AudioContext | null = null;

  #stopMeter(): void {
    if (this.#meter !== null) cancelAnimationFrame(this.#meter);
    this.#meter = null;
    void this.#audio?.close().catch(() => undefined);
    this.#audio = null;
  }

  #teardown(): void {
    this.#recorder = null;
    this.#remote = null;
    this.#stream = null;
    this.#chunks = [];
  }
}

function pickMimeType(): string | undefined {
  const candidates = ["audio/webm;codecs=opus", "audio/webm", "audio/ogg;codecs=opus", "audio/mp4"];
  return candidates.find((type) => MediaRecorder.isTypeSupported?.(type));
}
