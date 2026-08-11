/**
 * Microphone permission (DICT-4).
 *
 * Office.context.devicePermission exists only in Office on the web running in
 * a Chromium browser. On desktop the call throws and the WebView's own prompt
 * is what governs access, so the only correct behaviour is to try getUserMedia
 * and let the host ask.
 *
 * Grants do not reliably survive a pane refresh, so nothing here caches a
 * "yes" — every recording attempt re-checks and re-requests.
 */
import { capabilities } from "../ppt/caps.ts";

export type PermissionOutcome =
  | { state: "granted" }
  | { state: "denied"; reason: string }
  | { state: "needs-reload"; reason: string };

interface DevicePermissionApi {
  requestPermissions?(types: unknown[]): Promise<unknown>;
  requestPermissionsAsync?(types: unknown[], callback: (result: { status: unknown; error?: Error }) => void): void;
}

function devicePermissionApi(): DevicePermissionApi | null {
  const api = (Office as unknown as { context?: { devicePermission?: DevicePermissionApi } }).context
    ?.devicePermission;
  return api ?? null;
}

export function isWebPlatform(): boolean {
  return capabilities().isWeb;
}

/**
 * Asks Office for microphone access on the web. Returns "needs-reload" when
 * the grant landed, because the pane has to reload before getUserMedia sees it.
 */
export async function requestOfficeMicrophonePermission(): Promise<PermissionOutcome> {
  if (!isWebPlatform()) {
    return { state: "granted" }; // Desktop: the WebView prompt applies instead.
  }

  const api = devicePermissionApi();
  const type = (Office as unknown as { DevicePermissionType?: { microphone?: unknown } }).DevicePermissionType
    ?.microphone;
  if (!api || type === undefined) {
    return {
      state: "denied",
      reason:
        "This Office build does not expose the device permission service, so the pane cannot ask for the microphone. " +
        "Use Windows Voice typing or macOS Dictation into the message box instead.",
    };
  }

  try {
    if (api.requestPermissions) {
      await api.requestPermissions([type]);
    } else if (api.requestPermissionsAsync) {
      await new Promise<void>((resolve, reject) =>
        api.requestPermissionsAsync!([type], (result) =>
          result.error ? reject(result.error) : resolve()
        )
      );
    }
    return {
      state: "needs-reload",
      reason: "Microphone access granted. The pane needs to reload before it can use it.",
    };
  } catch (err) {
    return {
      state: "denied",
      reason: err instanceof Error ? err.message : "The microphone request was refused.",
    };
  }
}

/**
 * Opens the microphone. Callers must treat a failure here as ordinary — the
 * permission may have lapsed since the last recording.
 */
export async function openMicrophone(): Promise<MediaStream> {
  if (!navigator.mediaDevices?.getUserMedia) {
    throw new Error("This Office webview does not expose getUserMedia, so in-pane recording is unavailable.");
  }
  try {
    return await navigator.mediaDevices.getUserMedia({
      audio: { echoCancellation: true, noiseSuppression: true, channelCount: 1 },
    });
  } catch (err) {
    const name = err instanceof DOMException ? err.name : "";
    if (name === "NotAllowedError" && isWebPlatform()) {
      const outcome = await requestOfficeMicrophonePermission();
      if (outcome.state === "needs-reload") throw new Error(outcome.reason + " Reload the pane and try again.");
      throw new Error(outcome.state === "denied" ? outcome.reason : "Microphone access was refused.");
    }
    if (name === "NotFoundError") throw new Error("No microphone was found on this device.");
    throw new Error(err instanceof Error ? err.message : "Could not open the microphone.");
  }
}

export function reloadPane(): void {
  window.location.reload();
}
