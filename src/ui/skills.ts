/**
 * Skill management (SKILL-3, SKILL-5).
 *
 * Skills are markdown files. The editor here is a text box over that file, and
 * export writes exactly what import reads, so sharing a skill with a colleague
 * is sending them a .md.
 */
import { ICONS, clear, el } from "../lib/dom.ts";
import { errorMessage, relativeTime } from "../lib/util.ts";
import type { Skill, SkillScope } from "../skills/store.ts";
import {
  createSkill,
  deleteSkill,
  duplicateSkill,
  fromMarkdown,
  listSkills,
  renameSkill,
  saveSkill,
  toMarkdown,
} from "../skills/store.ts";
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
  textarea,
} from "./primitives.ts";

export interface SkillsHandlers {
  onBack(): void;
  docKey: string;
  presentationTitle: string;
  onChanged(): void;
}

export function renderSkills(handlers: SkillsHandlers): HTMLElement {
  const addButton = iconButton({ path: ICONS.plus, label: "New skill", onClick: () => openEditor(null) });
  const { root, body } = panel({ title: "Skills", onBack: handlers.onBack, actions: [addButton] });

  const renderList = async (): Promise<void> => {
    clear(body);
    const skills = await listSkills(handlers.docKey);

    body.appendChild(
      help(
        "A skill is a saved instruction set you invoke from the composer with a slash. " +
          "They are stored on this device as markdown — export one to share it."
      )
    );

    if (skills.length === 0) {
      body.appendChild(el("p", { class: "muted", text: "No skills yet." }));
    } else {
      const list = el("div", {});
      for (const skill of skills) {
        list.appendChild(
          listItem({
            title: `/${skill.slug}`,
            meta: `${skill.description || skill.name} · ${skill.scope === "presentation" ? "this presentation" : "personal"} · ${relativeTime(skill.updatedAt)}`,
            onClick: () => openEditor(skill),
          })
        );
      }
      body.appendChild(section("Your skills", list));
    }

    body.appendChild(
      row(
        button({ label: "New skill", variant: "primary", onClick: () => openEditor(null) }),
        button({
          label: "Import",
          onClick: () => {
            const picker = el("input", { type: "file", accept: ".md,text/markdown,text/plain" });
            picker.addEventListener("change", async () => {
              const file = picker.files?.[0];
              if (!file) return;
              try {
                const parsed = fromMarkdown(await file.text(), file.name.replace(/\.md$/i, ""));
                await createSkill({ ...parsed, docKey: handlers.docKey });
                handlers.onChanged();
                await renderList();
              } catch (err) {
                window.alert(errorMessage(err));
              }
            });
            picker.click();
          },
        })
      )
    );
  };

  const openEditor = (existing: Skill | null): void => {
    clear(body);

    const nameInput = input({ value: existing?.name ?? "", placeholder: "Tighten bullets" });
    const descInput = input({
      value: existing?.description ?? "",
      placeholder: "Rewrites the selected slide's bullets to five words or fewer",
    });
    const scopeSelect = select<SkillScope>({
      value: existing?.scope ?? "personal",
      options: [
        { value: "personal", label: "Personal — available in every deck" },
        { value: "presentation", label: `This presentation only` },
      ],
      onChange: () => undefined,
    });
    const bodyInput = textarea({
      value: existing?.body ?? "",
      rows: 12,
      placeholder:
        "Rewrite every bullet on the selected slides so that:\n" +
        "- no bullet is longer than five words\n" +
        "- the verb comes first\n" +
        "- numbers keep their units\n\n" +
        "Leave titles and speaker notes alone.",
    });

    const save = async (): Promise<void> => {
      const name = nameInput.value.trim();
      if (!name) {
        window.alert("Give the skill a name — it becomes the slash command.");
        return;
      }
      try {
        if (existing) {
          const renamed = name !== existing.name
            ? await renameSkill(existing, name, handlers.docKey)
            : existing;
          await saveSkill({
            ...renamed,
            description: descInput.value.trim(),
            body: bodyInput.value,
            scope: scopeSelect.value as SkillScope,
            docKey: scopeSelect.value === "presentation" ? handlers.docKey : undefined,
          });
        } else {
          await createSkill({
            name,
            description: descInput.value.trim(),
            body: bodyInput.value,
            scope: scopeSelect.value as SkillScope,
            docKey: handlers.docKey,
          });
        }
        handlers.onChanged();
        await renderList();
      } catch (err) {
        window.alert(errorMessage(err));
      }
    };

    const actions = [
      button({ label: "Save", variant: "primary", onClick: () => void save() }),
      button({ label: "Cancel", onClick: () => void renderList() }),
    ];

    if (existing) {
      actions.push(
        button({
          label: "Duplicate",
          onClick: async () => {
            await duplicateSkill(existing, handlers.docKey);
            handlers.onChanged();
            await renderList();
          },
        }),
        button({
          label: "Export",
          onClick: () => {
            const blob = new Blob([toMarkdown(existing)], { type: "text/markdown" });
            const url = URL.createObjectURL(blob);
            const link = el("a", { href: url, download: `${existing.slug}.md` });
            link.click();
            setTimeout(() => URL.revokeObjectURL(url), 1000);
          },
        }),
        button({
          label: "Delete",
          variant: "danger",
          onClick: async () => {
            if (!window.confirm(`Delete the "${existing.name}" skill?`)) return;
            await deleteSkill(existing.id);
            handlers.onChanged();
            await renderList();
          },
        })
      );
    }

    body.appendChild(
      section(
        existing ? `Edit /${existing.slug}` : "New skill",
        field("Name", nameInput, "Becomes the slash command."),
        field("Description", descInput, "Shown on the pill and in the slash list."),
        field("Scope", scopeSelect, `Presentation-scoped skills follow "${handlers.presentationTitle || "this deck"}".`),
        field("Instructions", bodyInput),
        el("div", { class: "row" }, ...actions)
      )
    );
  };

  void renderList();
  return root;
}
