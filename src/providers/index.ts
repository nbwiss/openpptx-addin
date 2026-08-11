import type { ProviderId } from "../lib/store.ts";
import { store } from "../lib/store.ts";
import { createAnthropicWireProvider } from "./anthropic.ts";
import { OpenAiCompatibleProvider } from "./openai.ts";
import type { Provider } from "./types.ts";

export const PROVIDERS: Array<{ id: ProviderId; label: string; hint: string }> = [
  { id: "anthropic", label: "Anthropic", hint: "Direct API key. Requires the direct-browser-access header." },
  { id: "bedrock", label: "Amazon Bedrock", hint: "Signed with your AWS access key. Use scoped or short-lived credentials." },
  { id: "vertex", label: "Google Vertex AI", hint: "Bearer token from `gcloud auth print-access-token`. Expires hourly." },
  { id: "foundry", label: "Azure AI Foundry", hint: "Your Foundry endpoint plus its key." },
  { id: "openai", label: "OpenAI-compatible", hint: "Any endpoint speaking /chat/completions." },
  { id: "gateway", label: "Local gateway", hint: "Ollama, LiteLLM, vLLM, LM Studio. Must allow CORS." },
];

export function providerLabel(id: ProviderId): string {
  return PROVIDERS.find((p) => p.id === id)?.label ?? id;
}

/** Builds a provider from current settings. Cheap — call it per request. */
export function createProvider(): Provider {
  const settings = store.settings;
  const secrets = store.secrets;

  switch (settings.provider) {
    case "openai":
      return new OpenAiCompatibleProvider("openai", "OpenAI-compatible endpoint", settings, secrets);
    case "gateway":
      return new OpenAiCompatibleProvider("gateway", "Local gateway", settings, secrets);
    default:
      return createAnthropicWireProvider(settings.provider, settings, secrets);
  }
}

/** True for wires where the internal message shape survives a round trip. */
export function usesAnthropicWire(id: ProviderId = store.settings.provider): boolean {
  return id !== "openai" && id !== "gateway";
}

export { ProviderError } from "./types.ts";
export type { Provider, ModelRecord, CompletionRequest, StreamEvent, Message, ContentBlock } from "./types.ts";
