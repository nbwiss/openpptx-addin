/**
 * AWS Signature Version 4, in the browser, over WebCrypto.
 *
 * Bedrock has no API-key auth, so a BYOK build has to sign. The credentials
 * stay in the same client-side-only bucket as every other secret (KEY-1); use
 * a scoped IAM user or short-lived STS credentials, never a root key.
 */

const encoder = new TextEncoder();

function hex(buffer: ArrayBuffer | Uint8Array): string {
  const bytes = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);
  return Array.from(bytes, (b) => b.toString(16).padStart(2, "0")).join("");
}

async function sha256(data: string | Uint8Array): Promise<string> {
  const bytes = typeof data === "string" ? encoder.encode(data) : data;
  return hex(await crypto.subtle.digest("SHA-256", bytes as BufferSource));
}

async function hmac(key: Uint8Array, data: string): Promise<Uint8Array> {
  const cryptoKey = await crypto.subtle.importKey("raw", key as BufferSource, { name: "HMAC", hash: "SHA-256" }, false, [
    "sign",
  ]);
  return new Uint8Array(await crypto.subtle.sign("HMAC", cryptoKey, encoder.encode(data)));
}

/** RFC 3986 encoding — encodeURIComponent leaves !'()* alone and AWS does not. */
function uriEncode(value: string): string {
  return encodeURIComponent(value).replace(/[!'()*]/g, (c) => `%${c.charCodeAt(0).toString(16).toUpperCase()}`);
}

export interface SigV4Credentials {
  accessKeyId: string;
  secretAccessKey: string;
  sessionToken?: string;
}

export interface SignedRequest {
  url: string;
  headers: Record<string, string>;
}

/**
 * Signs a POST. `pathSegments` are raw (unencoded) — the URL gets them encoded
 * once, the canonical request twice, per the SigV4 spec for non-S3 services.
 */
export async function signRequest(opts: {
  region: string;
  service: string;
  host: string;
  pathSegments: string[];
  query?: Record<string, string>;
  body: string;
  credentials: SigV4Credentials;
  headers?: Record<string, string>;
  now?: Date;
}): Promise<SignedRequest> {
  const now = opts.now ?? new Date();
  const amzDate = now.toISOString().replace(/[:-]|\.\d{3}/g, "");
  const dateStamp = amzDate.slice(0, 8);

  const urlPath = "/" + opts.pathSegments.map(uriEncode).join("/");
  const canonicalPath = "/" + opts.pathSegments.map((s) => uriEncode(uriEncode(s))).join("/");

  const query = opts.query ?? {};
  const canonicalQuery = Object.keys(query)
    .sort()
    .map((k) => `${uriEncode(k)}=${uriEncode(query[k])}`)
    .join("&");

  const headers: Record<string, string> = {
    host: opts.host,
    "x-amz-date": amzDate,
    ...(opts.credentials.sessionToken ? { "x-amz-security-token": opts.credentials.sessionToken } : {}),
    ...Object.fromEntries(Object.entries(opts.headers ?? {}).map(([k, v]) => [k.toLowerCase(), v])),
  };

  const sortedNames = Object.keys(headers).sort();
  const canonicalHeaders = sortedNames.map((n) => `${n}:${headers[n].trim().replace(/\s+/g, " ")}\n`).join("");
  const signedHeaders = sortedNames.join(";");
  const payloadHash = await sha256(opts.body);

  const canonicalRequest = [
    "POST",
    canonicalPath,
    canonicalQuery,
    canonicalHeaders,
    signedHeaders,
    payloadHash,
  ].join("\n");

  const scope = `${dateStamp}/${opts.region}/${opts.service}/aws4_request`;
  const stringToSign = ["AWS4-HMAC-SHA256", amzDate, scope, await sha256(canonicalRequest)].join("\n");

  let key: Uint8Array = encoder.encode(`AWS4${opts.credentials.secretAccessKey}`);
  for (const part of [dateStamp, opts.region, opts.service, "aws4_request"]) key = await hmac(key, part);
  const signature = hex(await hmac(key, stringToSign));

  return {
    url: `https://${opts.host}${urlPath}${canonicalQuery ? `?${canonicalQuery}` : ""}`,
    headers: {
      ...headers,
      Authorization:
        `AWS4-HMAC-SHA256 Credential=${opts.credentials.accessKeyId}/${scope}, ` +
        `SignedHeaders=${signedHeaders}, Signature=${signature}`,
    },
  };
}
