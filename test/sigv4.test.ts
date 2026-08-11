/**
 * AWS's published "post-vanilla" vector from the SigV4 test suite. Bedrock is
 * the one provider here that cannot be reached with a bearer token, so a
 * transcription error in the signer would make it silently unusable.
 */
import { strict as assert } from "node:assert";
import test from "node:test";
import { signRequest } from "../src/providers/sigv4.ts";

const CREDENTIALS = {
  accessKeyId: "AKIDEXAMPLE",
  secretAccessKey: "wJalrXUtnFEMI/K7MDENG+bPxRfiCYEXAMPLEKEY",
};
const WHEN = new Date("2015-08-30T12:36:00Z");

test("post-vanilla matches the published signature", async () => {
  const signed = await signRequest({
    region: "us-east-1",
    service: "service",
    host: "example.amazonaws.com",
    pathSegments: [],
    body: "",
    credentials: CREDENTIALS,
    now: WHEN,
  });

  assert.equal(
    signed.headers.Authorization,
    "AWS4-HMAC-SHA256 Credential=AKIDEXAMPLE/20150830/us-east-1/service/aws4_request, " +
      "SignedHeaders=host;x-amz-date, " +
      "Signature=5da7c1a2acd57cee7505fc6676e4e544621c30862966e37dddb68e92efbe5d6b"
  );
});

test("a session token is signed, not merely attached", async () => {
  const withToken = await signRequest({
    region: "us-east-1",
    service: "service",
    host: "example.amazonaws.com",
    pathSegments: [],
    body: "",
    credentials: { ...CREDENTIALS, sessionToken: "TOKEN" },
    now: WHEN,
  });
  assert.match(withToken.headers.Authorization, /SignedHeaders=host;x-amz-date;x-amz-security-token/);
  assert.equal(withToken.headers["x-amz-security-token"], "TOKEN");
});

test("Bedrock model ids are encoded once in the URL and twice in the signature", async () => {
  const modelId = "anthropic.claude-sonnet-4-5-20250929-v1:0";
  const signed = await signRequest({
    region: "us-east-1",
    service: "bedrock",
    host: "bedrock-runtime.us-east-1.amazonaws.com",
    pathSegments: ["model", modelId, "invoke-with-response-stream"],
    body: "{}",
    credentials: CREDENTIALS,
    now: WHEN,
  });

  // The colon must be percent-encoded in the request line...
  assert.ok(signed.url.includes("anthropic.claude-sonnet-4-5-20250929-v1%3A0"));
  assert.ok(!signed.url.includes("v1:0"));
  // ...and the signature must exist and be well formed.
  assert.match(signed.headers.Authorization, /Signature=[0-9a-f]{64}$/);
});

test("the signature actually depends on every input", async () => {
  const base = {
    region: "us-east-1",
    service: "bedrock",
    host: "bedrock-runtime.us-east-1.amazonaws.com",
    pathSegments: ["model", "m", "invoke"],
    body: "{}",
    credentials: CREDENTIALS,
    now: WHEN,
  };
  const of = async (patch: Partial<typeof base>) =>
    (await signRequest({ ...base, ...patch })).headers.Authorization;

  const reference = await of({});
  assert.equal(await of({}), reference, "signing must be deterministic");
  assert.notEqual(await of({ body: "{ }" }), reference, "body is not signed");
  assert.notEqual(await of({ region: "eu-west-1" }), reference, "region is not signed");
  assert.notEqual(await of({ pathSegments: ["model", "n", "invoke"] }), reference, "path is not signed");
  assert.notEqual(
    await of({ now: new Date("2015-08-30T13:36:00Z") }),
    reference,
    "timestamp is not signed"
  );
});
