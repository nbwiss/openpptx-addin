/**
 * Skills (SKILL-1 … SKILL-5).
 *
 * A skill is a markdown file with YAML-ish front matter — the same shape you
 * would keep in a repo. Storing them as plain markdown means a team can share
 * one by sending the file, diff it in review, and keep it under version
 * control, none of which works if the canonical form is a database row.
 */
import { idb } from "../lib/idb.ts";
import { uid } from "../lib/util.ts";

export type SkillScope = "personal" | "presentation";

export interface Skill {
  id: string;
  /** Slash-command name: lowercase, hyphenated, unique. */
  slug: string;
  name: string;
  description: string;
  body: string;
  scope: SkillScope;
  /** Present when scope is "presentation". */
  docKey?: string;
  createdAt: number;
  updatedAt: number;
}

export function slugify(input: string): string {
  return (
    input
      .toLowerCase()
      .replace(/[^a-z0-9]+/g, "-")
      .replace(/^-+|-+$/g, "")
      .slice(0, 40) || "skill"
  );
}

/* --------------------------------------------------------------- markdown */

/**
 * SKILL-3: the on-disk format. Deliberately boring — front matter plus a body,
 * readable and editable without this add-in.
 */
export function toMarkdown(skill: Skill): string {
  return (
    `---\n` +
    `name: ${skill.name}\n` +
    `slug: ${skill.slug}\n` +
    `description: ${skill.description.replace(/\n/g, " ")}\n` +
    `scope: ${skill.scope}\n` +
    `---\n\n` +
    skill.body.trimEnd() +
    "\n"
  );
}

export function fromMarkdown(text: string, fallbackName = "Imported skill"): Omit<Skill, "id" | "createdAt" | "updatedAt"> {
  const match = /^---\r?\n([\s\S]*?)\r?\n---\r?\n?/.exec(text);
  const meta: Record<string, string> = {};
  let body = text;

  if (match) {
    body = text.slice(match[0].length);
    for (const line of match[1].split(/\r?\n/)) {
      const colon = line.indexOf(":");
      if (colon === -1) continue;
      meta[line.slice(0, colon).trim().toLowerCase()] = line.slice(colon + 1).trim();
    }
  }

  const name = meta.name || firstHeading(body) || fallbackName;
  return {
    name,
    slug: slugify(meta.slug || name),
    description: meta.description || "",
    scope: meta.scope === "presentation" ? "presentation" : "personal",
    body: body.trim(),
  };
}

function firstHeading(body: string): string {
  return /^#\s+(.+)$/m.exec(body)?.[1]?.trim() ?? "";
}

/* ---------------------------------------------------------------- storage */

export async function listSkills(docKey: string): Promise<Skill[]> {
  const all = await idb.all<Skill>("skills");
  return all
    .filter((s) => s.scope === "personal" || s.docKey === docKey)
    .sort((a, b) => a.name.localeCompare(b.name));
}

export async function saveSkill(skill: Skill): Promise<Skill> {
  const next = { ...skill, updatedAt: Date.now() };
  await idb.put("skills", next);
  return next;
}

export async function createSkill(input: {
  name: string;
  description?: string;
  body: string;
  scope: SkillScope;
  docKey: string;
}): Promise<Skill> {
  const existing = await listSkills(input.docKey);
  const skill: Skill = {
    id: uid("skill_"),
    slug: uniqueSlug(slugify(input.name), existing),
    name: input.name.trim() || "Untitled skill",
    description: (input.description ?? "").trim(),
    body: input.body,
    scope: input.scope,
    docKey: input.scope === "presentation" ? input.docKey : undefined,
    createdAt: Date.now(),
    updatedAt: Date.now(),
  };
  await idb.put("skills", skill);
  return skill;
}

function uniqueSlug(base: string, existing: Skill[], ignoreId?: string): string {
  const taken = new Set(existing.filter((s) => s.id !== ignoreId).map((s) => s.slug));
  if (!taken.has(base)) return base;
  for (let n = 2; ; n++) {
    const candidate = `${base}-${n}`;
    if (!taken.has(candidate)) return candidate;
  }
}

export async function renameSkill(skill: Skill, name: string, docKey: string): Promise<Skill> {
  const existing = await listSkills(docKey);
  return saveSkill({ ...skill, name, slug: uniqueSlug(slugify(name), existing, skill.id) });
}

export async function duplicateSkill(skill: Skill, docKey: string): Promise<Skill> {
  return createSkill({
    name: `${skill.name} copy`,
    description: skill.description,
    body: skill.body,
    scope: skill.scope,
    docKey,
  });
}

export async function deleteSkill(id: string): Promise<void> {
  await idb.delete("skills", id);
}

/* -------------------------------------------------------------- invocation */

export interface SkillInvocation {
  skill: Skill;
  /** SKILL-4: everything the user typed after the slash command. */
  args: string;
}

/** Matches a leading `/slug rest of the message`. */
export function parseInvocation(text: string, skills: Skill[]): SkillInvocation | null {
  const match = /^\/([a-z0-9-]+)(?:\s+([\s\S]*))?$/i.exec(text.trim());
  if (!match) return null;
  const skill = skills.find((s) => s.slug === match[1].toLowerCase());
  return skill ? { skill, args: (match[2] ?? "").trim() } : null;
}

/**
 * The text actually sent for a skill invocation. The body is quoted as an
 * instruction block so the model can tell the user's standing skill apart from
 * the arguments they typed this turn.
 */
export function renderInvocation(invocation: SkillInvocation): string {
  const { skill, args } = invocation;
  return (
    `The user invoked the skill "${skill.name}" (/${skill.slug}). Follow it for this turn.\n\n` +
    `<skill>\n${skill.body.trim()}\n</skill>\n\n` +
    (args ? `Arguments the user passed with it:\n${args}` : "The user passed no arguments.")
  );
}

/** Prefix-matching for the composer's slash autocomplete. */
export function matchSkills(prefix: string, skills: Skill[]): Skill[] {
  const q = prefix.replace(/^\//, "").toLowerCase();
  if (!q) return skills;
  return skills.filter((s) => s.slug.startsWith(q) || s.name.toLowerCase().includes(q));
}
