/**
 * Connectors (CONN-2, CONN-3).
 *
 * Adding a server does not expose anything. Its tools are listed, and each one
 * has to be ticked before the model ever sees it — including read-only tools,
 * because connector output is untrusted input for prompt injection (CONN-4).
 */
import { ICONS, clear, el } from "../lib/dom.ts";
import { maskKey, store } from "../lib/store.ts";
import type { McpServerConfig } from "../lib/store.ts";
import { errorMessage, plural, uid } from "../lib/util.ts";
import { clientFor, dropClient } from "../mcp/client.ts";
import type { McpTool } from "../mcp/client.ts";
import {
  button,
  field,
  help,
  iconButton,
  input,
  listItem,
  panel,
  row,
  section,
  select,
  toggle,
  warnBox,
} from "./primitives.ts";

export interface ConnectorHandlers {
  onBack(): void;
}

export function renderConnectors(handlers: ConnectorHandlers): HTMLElement {
  const addButton = iconButton({ path: ICONS.plus, label: "Add a server", onClick: () => openEditor(null) });
  const { root, body } = panel({ title: "Connectors", onBack: handlers.onBack, actions: [addButton] });

  const renderList = (): void => {
    clear(body);
    const servers = store.settings.mcpServers;

    body.appendChild(
      help(
        "Model Context Protocol servers, over HTTP or SSE. A task pane cannot start a local process, " +
          "so stdio servers are out of reach."
      )
    );

    if (servers.length === 0) {
      body.appendChild(el("p", { class: "muted", text: "No servers configured." }));
    } else {
      const list = el("div", {});
      for (const server of servers) {
        list.appendChild(
          listItem({
            title: server.name,
            meta:
              `${server.transport.toUpperCase()} · ${server.enabled ? "enabled" : "disabled"} · ` +
              `${plural(server.enabledTools.length, "tool")} allowed`,
            onClick: () => openEditor(server),
          })
        );
      }
      body.appendChild(section("Servers", list));
    }

    body.appendChild(button({ label: "Add a server", variant: "primary", onClick: () => openEditor(null) }));
  };

  const openEditor = (existing: McpServerConfig | null): void => {
    clear(body);
    const draft: McpServerConfig = existing
      ? { ...existing }
      : {
          id: uid("mcp_"),
          name: "",
          url: "",
          transport: "http",
          enabled: true,
          enabledTools: [],
        };

    const nameInput = input({ value: draft.name, placeholder: "Internal knowledge base" });
    const urlInput = input({ value: draft.url, placeholder: "https://mcp.example.com/mcp" });
    const headerInput = input({ value: draft.authHeader ?? "", placeholder: "Authorization" });

    const persist = (patch: Partial<McpServerConfig>): void => {
      Object.assign(draft, patch);
      const servers = store.settings.mcpServers.filter((s) => s.id !== draft.id);
      const next = existing || draft.name || draft.url ? [...servers, { ...draft }] : servers;
      store.update({ mcpServers: next.sort((a, b) => a.name.localeCompare(b.name)) });
      dropClient(draft.id);
    };

    const toolsHost = el("div", {});
    const status = el("div", { class: "tiny", text: "" });

    const loadTools = async (): Promise<void> => {
      status.textContent = "Connecting…";
      clear(toolsHost);
      try {
        const tools = await clientFor(draft).listTools(new AbortController().signal);
        status.textContent = `${plural(tools.length, "tool")} advertised. Tick the ones this add-in may use.`;
        renderTools(tools);
      } catch (err) {
        status.textContent = errorMessage(err);
      }
    };

    const renderTools = (tools: McpTool[]): void => {
      clear(toolsHost);
      for (const tool of tools) {
        const enabled = draft.enabledTools.includes(tool.name);
        toolsHost.appendChild(
          toggle({
            label: `${tool.name}${tool.writes ? " (writes)" : ""}`,
            checked: enabled,
            onChange: (checked) => {
              draft.enabledTools = checked
                ? [...new Set([...draft.enabledTools, tool.name])]
                : draft.enabledTools.filter((n) => n !== tool.name);
              persist({});
            },
          })
        );
        if (tool.description) {
          toolsHost.appendChild(el("div", { class: "tiny", text: tool.description }));
        }
      }
    };

    const credential = store.secrets.mcp[draft.id] ?? "";
    const credentialHost = el("div", { class: "field" });
    const renderCredential = (): void => {
      clear(credentialHost);
      credentialHost.appendChild(el("span", { class: "field__label", text: "Credential" }));
      const current = store.secrets.mcp[draft.id] ?? "";
      if (current) {
        credentialHost.appendChild(
          row(
            el("span", { class: "muted row__grow", text: maskKey(current) }),
            button({
              label: "Clear",
              variant: "danger",
              onClick: () => {
                const mcp = { ...store.secrets.mcp };
                delete mcp[draft.id];
                store.updateSecrets({ mcp });
                renderCredential();
              },
            })
          )
        );
      } else {
        credentialHost.appendChild(
          input({
            type: "password",
            placeholder: "Token or full header value",
            onChange: (value) => {
              if (!value.trim()) return;
              store.updateSecrets({ mcp: { ...store.secrets.mcp, [draft.id]: value.trim() } });
              renderCredential();
            },
          })
        );
      }
    };
    renderCredential();
    void credential;

    body.appendChild(
      section(
        existing ? `Edit ${existing.name}` : "Add a server",
        warnBox(
          "Anything a connector returns is treated as untrusted data. It is fenced before the model sees it, " +
            "and connector tools that write go through the same confirmation as edits to your deck."
        ),
        field("Name", nameInput),
        field("URL", urlInput),
        field(
          "Transport",
          select<"http" | "sse">({
            value: draft.transport,
            options: [
              { value: "http", label: "Streamable HTTP" },
              { value: "sse", label: "HTTP + SSE (legacy)" },
            ],
            onChange: (value) => persist({ transport: value }),
          })
        ),
        credentialHost,
        field("Credential header", headerInput, "Defaults to Authorization with a Bearer prefix."),
        toggle({
          label: "Enabled",
          checked: draft.enabled,
          onChange: (checked) => persist({ enabled: checked }),
        }),
        row(
          button({
            label: "Save and list tools",
            variant: "primary",
            onClick: () => {
              if (!nameInput.value.trim() || !urlInput.value.trim()) {
                window.alert("A connector needs a name and a URL.");
                return;
              }
              persist({
                name: nameInput.value.trim(),
                url: urlInput.value.trim(),
                authHeader: headerInput.value.trim() || undefined,
              });
              void loadTools();
            },
          }),
          button({ label: "Back", onClick: renderList }),
          existing
            ? button({
                label: "Remove",
                variant: "danger",
                onClick: () => {
                  if (!window.confirm(`Remove the "${existing.name}" connector?`)) return;
                  const mcp = { ...store.secrets.mcp };
                  delete mcp[existing.id];
                  store.updateSecrets({ mcp });
                  store.update({ mcpServers: store.settings.mcpServers.filter((s) => s.id !== existing.id) });
                  dropClient(existing.id);
                  renderList();
                },
              })
            : null
        ),
        status,
        toolsHost
      )
    );

    if (existing) void loadTools();
  };

  renderList();
  return root;
}
