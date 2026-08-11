# Privacy

There is no backend. This add-in is a set of static files; nobody operates a service on your behalf, and there is nothing for anyone to log.

## What leaves your device

Only requests you cause, only to endpoints you configured:

| Destination | When | What |
| --- | --- | --- |
| Your model endpoint | You send a message | The conversation, your instructions, the deck's layout catalog, tool definitions and tool results, and any files you attached |
| Your speech-to-text endpoint | You use the in-pane microphone | The recorded audio |
| Your MCP servers | The model calls a connector tool you enabled | The tool arguments |
| A URL you ask the add-in to read | You paste a URL to ingest | An HTTP request to that URL, or to the proxy you configured |
| `appsforoffice.microsoft.com` | The pane loads | Office.js itself, which Microsoft requires be loaded from their CDN |
| Wherever you deployed the add-in | The pane loads | The add-in's own HTML, CSS and JavaScript |

No telemetry. No analytics. No crash reporting. No error beacons. No update checks. No fonts, icons or scripts from third-party CDNs.

## What stays on your device

| Data | Where |
| --- | --- |
| API keys and connector credentials | `localStorage`, in a bucket separate from everything else |
| Settings and instructions | `localStorage` |
| Chat history | IndexedDB |
| Skills | IndexedDB |
| Slide snapshots for revert | IndexedDB, capped at the 40 most recent |
| Template catalog cache | IndexedDB, per document |

None of it syncs. None of it uploads. It survives add-in updates and reinstalls because it is keyed to the pane's origin. Deleting it is unrecoverable — there is no server copy.

## Your keys

Browser storage is not a secret store. Keys are held unencrypted in `localStorage`, readable by anything with access to that browser profile. Use keys scoped to this purpose, and revoke them if the device is shared or lost.

The add-in masks stored keys in the UI, showing only the last four characters, and offers clear and replace rather than reveal. Exporting your configuration never includes a secret.

## What is written into your .pptx

One thing: a random opaque document identifier, stored in Office document settings, used to scope per-deck preferences locally. No content, no keys, no instructions, no history. Sharing the deck shares that identifier and nothing else.

Shapes and slides the add-in creates carry tags marking them as its own, so a later turn can find and revise its own work.

## Third parties

Whatever you point it at. Your model provider, speech provider and MCP servers each have their own terms and their own retention behaviour. This add-in has no view into any of it, and makes no representation about it.
