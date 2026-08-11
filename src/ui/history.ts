/**
 * Chat history view (HIST-2 … HIST-6). Reached from the composer header,
 * newest first, with the presentation each chat belongs to.
 */
import { ICONS, clear, el } from "../lib/dom.ts";
import { plural, relativeTime, truncate } from "../lib/util.ts";
import type { Chat } from "../history/store.ts";
import { countChats, deleteAllChats, deleteChat, listChats } from "../history/store.ts";
import { button, iconButton, listItem, panel, rowBetween, section } from "./primitives.ts";

export interface HistoryHandlers {
  onBack(): void;
  onResume(chat: Chat): void;
  /** HIST-4: a clean thread without discarding the current one. */
  onNewChat(): void;
  currentChatId: string | null;
}

export function renderHistory(handlers: HistoryHandlers): HTMLElement {
  const newButton = iconButton({ path: ICONS.plus, label: "New chat", onClick: handlers.onNewChat });
  const { root, body } = panel({ title: "Chats", onBack: handlers.onBack, actions: [newButton] });

  const render = async (): Promise<void> => {
    clear(body);
    const [chats, total] = await Promise.all([listChats(), countChats()]);

    if (chats.length === 0) {
      body.appendChild(
        el("p", { class: "muted", text: "No saved chats yet. Conversations are saved on this device as you use them." })
      );
      return;
    }

    const list = el("div", {});
    for (const chat of chats) {
      const remove = iconButton({
        path: ICONS.trash,
        label: `Delete "${chat.title}"`,
        onClick: async () => {
          await deleteChat(chat.id);
          await render();
        },
      });
      list.appendChild(
        listItem({
          title: chat.title,
          meta:
            `${relativeTime(chat.updatedAt)} · ${truncate(chat.presentationTitle || "Untitled presentation", 28)}` +
            (chat.id === handlers.currentChatId ? " · open" : ""),
          onClick: () => handlers.onResume(chat),
          trailing: remove,
        })
      );
    }
    body.appendChild(section("Saved chats", list));

    // HIST-5: the count sits next to the delete-all control.
    body.appendChild(
      rowBetween(
        el("span", { class: "muted", text: plural(total, "saved chat") }),
        button({
          label: "Delete all",
          variant: "danger",
          onClick: async () => {
            // HIST-6
            const ok = window.confirm(
              "Delete every saved chat on this device? Nothing is stored on a server, so this cannot be undone."
            );
            if (!ok) return;
            await deleteAllChats();
            await render();
          },
        })
      )
    );
  };

  void render();
  return root;
}
