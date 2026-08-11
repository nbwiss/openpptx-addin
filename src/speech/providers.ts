/**
 * Speech-to-text adapters (DICT-5).
 *
 * Configured entirely separately from the model provider, and deliberately not
 * routed through Anthropic: there is no public Anthropic transcription
 * endpoint, and the dictation used by the first-party product is account-gated
 * and unreachable with a direct API key, Bedrock, Vertex or Foundry.
 *
 * Deepgram supports real streaming from a browser, so it gets interim results
 * (DICT-6). Azure and Whisper-family endpoints are batch over HTTP; they
 * transcribe on stop and show a progress state instead of pretending.
 */
import type { SttProviderId } from "../lib/store.ts";
import { store } from "../lib/store.ts";

export interface SttAdapter {
  id: SttProviderId;
  label: string;
  /** DICT-7: shown in the pane before the first recording. */
  destination: string;
  supportsInterim: boolean;
  transcribe(audio: Blob, signal: AbortSignal): Promise<string>;
  /** Present only when supportsInterim. */
  openStream?(handlers: StreamHandlers): Promise<SttStream>;
}

export interface StreamHandlers {
  onInterim(text: string): void;
  onFinal(text: string): void;
  onError(message: string): void;
}

export interface SttStream {
  send(chunk: Blob): void;
  close(): Promise<void>;
}

function requireKey(label: string): string {
  const key = store.secrets.sttKey.trim();
  if (!key) throw new Error(`No ${label} key is set. Add one in Settings → Provider → Speech to text.`);
  return key;
}

/* ------------------------------------------------------------------ azure */

const azure: SttAdapter = {
  id: "azure",
  label: "Azure Speech",
  destination: "Audio is sent to Microsoft Azure Speech in the region you configured.",
  supportsInterim: false,
  async transcribe(audio, signal) {
    const key = requireKey("Azure Speech");
    const region = store.settings.sttRegion.trim();
    if (!region) throw new Error("Set your Azure Speech region (for example westeurope) in Settings.");
    const base =
      store.settings.sttBaseUrl.trim() || `https://${region}.stt.speech.microsoft.com`;
    const language = store.settings.sttModel.trim() || "en-US";

    const response = await fetch(
      `${base.replace(/\/+$/, "")}/speech/recognition/conversation/cognitiveservices/v1?language=${encodeURIComponent(language)}`,
      {
        method: "POST",
        headers: {
          "Ocp-Apim-Subscription-Key": key,
          "Content-Type": audio.type || "audio/webm; codecs=opus",
          Accept: "application/json",
        },
        body: audio,
        signal,
      }
    );
    if (!response.ok) throw new Error(`Azure Speech returned ${response.status}: ${await response.text()}`);
    const payload = (await response.json()) as { DisplayText?: string; RecognitionStatus?: string };
    if (payload.RecognitionStatus === "NoMatch") return "";
    return payload.DisplayText ?? "";
  },
};

/* --------------------------------------------------------------- deepgram */

const DEEPGRAM_HOST = "api.deepgram.com";

const deepgram: SttAdapter = {
  id: "deepgram",
  label: "Deepgram",
  destination: "Audio is streamed to Deepgram.",
  supportsInterim: true,
  async transcribe(audio, signal) {
    const key = requireKey("Deepgram");
    const base = store.settings.sttBaseUrl.trim() || `https://${DEEPGRAM_HOST}`;
    const model = store.settings.sttModel.trim() || "nova-3";
    const response = await fetch(
      `${base.replace(/\/+$/, "")}/v1/listen?model=${encodeURIComponent(model)}&smart_format=true&punctuate=true`,
      {
        method: "POST",
        headers: { Authorization: `Token ${key}`, "Content-Type": audio.type || "audio/webm" },
        body: audio,
        signal,
      }
    );
    if (!response.ok) throw new Error(`Deepgram returned ${response.status}: ${await response.text()}`);
    const payload = (await response.json()) as {
      results?: { channels?: Array<{ alternatives?: Array<{ transcript?: string }> }> };
    };
    return payload.results?.channels?.[0]?.alternatives?.[0]?.transcript ?? "";
  },

  async openStream(handlers) {
    const key = requireKey("Deepgram");
    const model = store.settings.sttModel.trim() || "nova-3";
    const url =
      `wss://${DEEPGRAM_HOST}/v1/listen?model=${encodeURIComponent(model)}` +
      `&smart_format=true&punctuate=true&interim_results=true&encoding=opus`;

    // The browser WebSocket API cannot set an Authorization header; Deepgram
    // accepts the key as a subprotocol instead.
    const socket = new WebSocket(url, ["token", key]);
    await new Promise<void>((resolve, reject) => {
      socket.addEventListener("open", () => resolve(), { once: true });
      socket.addEventListener("error", () => reject(new Error("Could not open the Deepgram stream.")), { once: true });
    });

    socket.addEventListener("message", (event) => {
      try {
        const payload = JSON.parse(String(event.data)) as {
          is_final?: boolean;
          channel?: { alternatives?: Array<{ transcript?: string }> };
        };
        const text = payload.channel?.alternatives?.[0]?.transcript ?? "";
        if (!text) return;
        if (payload.is_final) handlers.onFinal(text);
        else handlers.onInterim(text);
      } catch {
        /* keep-alive frames */
      }
    });
    socket.addEventListener("error", () => handlers.onError("The Deepgram stream failed."));

    return {
      send(chunk) {
        if (socket.readyState === WebSocket.OPEN) void chunk.arrayBuffer().then((b) => socket.send(b));
      },
      async close() {
        if (socket.readyState === WebSocket.OPEN) {
          socket.send(JSON.stringify({ type: "CloseStream" }));
          await new Promise((r) => setTimeout(r, 250));
        }
        socket.close();
      },
    };
  },
};

/* ---------------------------------------------------------------- whisper */

const whisper: SttAdapter = {
  id: "whisper",
  label: "Whisper-compatible",
  destination: "Audio is sent to the transcription endpoint you configured.",
  supportsInterim: false,
  async transcribe(audio, signal) {
    const base = store.settings.sttBaseUrl.trim();
    if (!base) throw new Error("Set the transcription endpoint base URL in Settings.");
    const model = store.settings.sttModel.trim() || "whisper-1";
    const key = store.secrets.sttKey.trim();

    const form = new FormData();
    form.append("file", audio, "audio.webm");
    form.append("model", model);

    const response = await fetch(`${base.replace(/\/+$/, "")}/audio/transcriptions`, {
      method: "POST",
      headers: key ? { Authorization: `Bearer ${key}` } : {},
      body: form,
      signal,
    });
    if (!response.ok) throw new Error(`Transcription returned ${response.status}: ${await response.text()}`);
    const payload = (await response.json()) as { text?: string };
    return payload.text ?? "";
  },
};

const ADAPTERS: Record<Exclude<SttProviderId, "none">, SttAdapter> = { azure, deepgram, whisper };

export function sttAdapter(): SttAdapter | null {
  const id = store.settings.sttProvider;
  return id === "none" ? null : ADAPTERS[id];
}

export const STT_PROVIDERS = [
  { id: "none" as const, label: "Off" },
  { id: "azure" as const, label: "Azure Speech" },
  { id: "deepgram" as const, label: "Deepgram (streams interim text)" },
  { id: "whisper" as const, label: "Whisper-compatible endpoint" },
];
