/**
 * System prompt assembly.
 *
 * THINK-7: everything stable goes here, in the system block, ordered from
 * least to most likely to change. Changing thinking parameters invalidates
 * cached *message* prefixes but leaves cached system prompts and tool
 * definitions intact, so putting the template catalog in a leading user
 * message — the obvious alternative — would throw the cache away every time
 * the user moved the effort slider.
 */
import type { Skill } from "../skills/store.ts";
import { store } from "../lib/store.ts";
import type { TemplateCatalog } from "../ppt/catalog.ts";
import { catalogPrompt } from "../ppt/catalog.ts";
import { capabilitySummary } from "../ppt/caps.ts";
import type { TextBlock } from "../providers/types.ts";

const CORE = `You are an assistant embedded in a PowerPoint task pane. You edit the user's open presentation directly through tools.

How to work:
- Read before you write. Call get_deck_outline once at the start of a task, and get_slide before editing a slide you have not read this turn.
- Work one slide at a time. Finish a slide completely — layout, text, notes — before moving to the next.
- Before generating more than one slide, state the plan as a short numbered outline and then build it. Do not ask for approval of the plan unless the request is ambiguous; build it.
- Prefer placeholders over drawn text boxes. add_slide with a layout and placeholder text is what keeps a deck on template; a free text box is an escape hatch.
- Use the deck's own layouts, theme fonts and theme colors. Do not introduce fonts or hex colors the user did not ask for.
- Charts must be real charts. Use insert_chart, never a picture of a chart and never a table standing in for one.
- Keep slide text tight. A bullet is a line, not a paragraph. If the content needs prose, put it in the speaker notes.
- When you cannot do something, say so plainly and say why. Do not simulate a capability you do not have.

How to talk:
- Be brief. The task pane is roughly 350 pixels wide.
- Report what you changed by slide number, not by internal id.
- No preamble, no restating the request, no summary of a summary.`;

const SELECTION_RULE = `Scope: the user has a selection in the deck, described in their message. Confine your edits to that selection unless they clearly ask for something wider. Do not touch other slides.`;

const VOLUNTEER_OFF = `Do only what was asked. Do not add slides, sections, notes, or formatting the user did not request, and do not suggest improvements unless asked.`;

const VOLUNTEER_ON = `If you notice something clearly wrong nearby — a broken layout, an inconsistent figure, a slide that contradicts another — mention it in one sentence after doing what was asked. Do not act on it uninvited.`;

export interface SystemPromptInput {
  catalog: TemplateCatalog | null;
  skills: Skill[];
  hasSelection: boolean;
}

export function buildSystemPrompt(input: SystemPromptInput): TextBlock[] {
  const blocks: string[] = [CORE, capabilitySummary()];

  if (input.catalog) {
    blocks.push(`# This deck's template\n\n${catalogPrompt(input.catalog)}`);
  } else {
    blocks.push(
      "# This deck's template\n\nThe template could not be read on this platform. " +
        "Call list_layouts to see what is available before adding slides."
    );
  }

  // SKILL-2: the model needs to know skills exist so it can suggest one; the
  // body is only injected when the user actually invokes it (SKILL-4).
  if (input.skills.length) {
    blocks.push(
      "# Available skills\n\n" +
        "The user has saved these reusable instruction sets. They invoke one by typing a slash command; " +
        "you cannot invoke them yourself, but you may suggest one by name.\n" +
        input.skills.map((s) => `- /${s.slug} — ${s.description || "no description"}`).join("\n")
    );
  }

  blocks.push(store.settings.volunteerImprovements ? VOLUNTEER_ON : VOLUNTEER_OFF);

  // AGENT-2: user instructions last, so they override the defaults above.
  const instructions = store.combinedInstructions;
  if (instructions) {
    blocks.push(`# The user's standing instructions\n\nThese override the guidance above.\n\n${instructions}`);
  }

  if (input.hasSelection) blocks.push(SELECTION_RULE);

  return blocks.map((text) => ({ type: "text" as const, text }));
}
