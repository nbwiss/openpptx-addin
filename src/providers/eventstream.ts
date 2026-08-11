/**
 * `application/vnd.amazon.eventstream` framing.
 *
 * Bedrock's streaming response is not SSE — it is AWS's binary event stream,
 * where each frame's payload is `{"bytes": "<base64 of one Anthropic SSE
 * event>"}`. Decoding it here means the Bedrock adapter can reuse the same
 * event parser as the direct Anthropic wire.
 */

interface Frame {
  headers: Record<string, string>;
  payload: Uint8Array;
}

function readHeaders(view: DataView, start: number, end: number): Record<string, string> {
  const headers: Record<string, string> = {};
  const decoder = new TextDecoder();
  let offset = start;

  while (offset < end) {
    const nameLength = view.getUint8(offset++);
    const name = decoder.decode(new Uint8Array(view.buffer, view.byteOffset + offset, nameLength));
    offset += nameLength;
    const type = view.getUint8(offset++);

    switch (type) {
      case 0:
        headers[name] = "true";
        break;
      case 1:
        headers[name] = "false";
        break;
      case 2:
        headers[name] = String(view.getInt8(offset));
        offset += 1;
        break;
      case 3:
        headers[name] = String(view.getInt16(offset));
        offset += 2;
        break;
      case 4:
        headers[name] = String(view.getInt32(offset));
        offset += 4;
        break;
      case 5:
        headers[name] = String(view.getBigInt64(offset));
        offset += 8;
        break;
      case 6:
      case 7: {
        const length = view.getUint16(offset);
        offset += 2;
        headers[name] = decoder.decode(new Uint8Array(view.buffer, view.byteOffset + offset, length));
        offset += length;
        break;
      }
      case 8:
        headers[name] = String(view.getBigInt64(offset));
        offset += 8;
        break;
      case 9:
        offset += 16;
        break;
      default:
        // Unknown header type: the rest of this header block is unparseable.
        return headers;
    }
  }
  return headers;
}

/** Yields decoded frames from a byte stream, buffering partial frames. */
export async function* readEventStream(
  body: ReadableStream<Uint8Array>,
  signal: AbortSignal
): AsyncGenerator<Frame> {
  const reader = body.getReader();
  const abort = () => void reader.cancel().catch(() => undefined);
  signal.addEventListener("abort", abort, { once: true });

  let buffer = new Uint8Array(0);

  try {
    for (;;) {
      const { done, value } = await reader.read();
      if (done) break;
      const next = new Uint8Array(buffer.length + value.length);
      next.set(buffer);
      next.set(value, buffer.length);
      buffer = next;

      for (;;) {
        if (buffer.length < 16) break;
        const view = new DataView(buffer.buffer, buffer.byteOffset, buffer.length);
        const totalLength = view.getUint32(0);
        if (totalLength > buffer.length) break;

        const headersLength = view.getUint32(4);
        const headers = readHeaders(view, 12, 12 + headersLength);
        const payload = buffer.slice(12 + headersLength, totalLength - 4);
        buffer = buffer.slice(totalLength);
        yield { headers, payload };
      }
    }
  } finally {
    signal.removeEventListener("abort", abort);
    reader.releaseLock?.();
  }
}

/**
 * Unwraps a Bedrock frame into the Anthropic event object it carries.
 * Returns null for keep-alives and frames we do not model.
 */
export function unwrapBedrockFrame(frame: Frame): Record<string, unknown> | null {
  const type = frame.headers[":event-type"] ?? frame.headers[":exception-type"];
  const text = new TextDecoder().decode(frame.payload);
  if (!text) return null;

  let outer: Record<string, unknown>;
  try {
    outer = JSON.parse(text) as Record<string, unknown>;
  } catch {
    return null;
  }

  if (frame.headers[":message-type"] === "exception" || frame.headers[":exception-type"]) {
    return { type: "error", error: { type: type ?? "error", message: String(outer.message ?? text) } };
  }

  if (typeof outer.bytes === "string") {
    try {
      return JSON.parse(atob(outer.bytes)) as Record<string, unknown>;
    } catch {
      return null;
    }
  }
  return outer;
}
