/**
 * SKILL-3 says skills are stored as plain markdown so they are diffable and
 * shareable. That is only true if export and import agree exactly.
 */
import { strict as assert } from "node:assert";
import test from "node:test";
import {
  fromMarkdown,
  matchSkills,
  parseInvocation,
  renderInvocation,
  slugify,
  toMarkdown,
} from "../src/skills/store.ts";
import type { Skill } from "../src/skills/store.ts";

const skill: Skill = {
  id: "skill_1",
  slug: "tighten-bullets",
  name: "Tighten bullets",
  description: "Rewrites bullets to five words or fewer",
  body: "Rewrite every bullet so that:\n\n- the verb comes first\n- no bullet exceeds five words\n\nLeave titles alone.",
  scope: "personal",
  createdAt: 0,
  updatedAt: 0,
};

test("markdown round-trips without losing the body", () => {
  const parsed = fromMarkdown(toMarkdown(skill));
  assert.equal(parsed.name, skill.name);
  assert.equal(parsed.slug, skill.slug);
  assert.equal(parsed.description, skill.description);
  assert.equal(parsed.scope, skill.scope);
  assert.equal(parsed.body, skill.body);
});

test("a markdown file with no front matter still imports", () => {
  const parsed = fromMarkdown("# Executive summary\n\nOpen with the ask.\n");
  assert.equal(parsed.name, "Executive summary");
  assert.equal(parsed.slug, "executive-summary");
  assert.equal(parsed.scope, "personal");
  assert.match(parsed.body, /Open with the ask\./);
});

test("presentation scope survives a round trip", () => {
  const scoped = fromMarkdown(toMarkdown({ ...skill, scope: "presentation" }));
  assert.equal(scoped.scope, "presentation");
});

test("slugs are safe to use as slash commands", () => {
  assert.equal(slugify("Tighten  Bullets!"), "tighten-bullets");
  assert.equal(slugify("  --Q3 Review--  "), "q3-review");
  assert.equal(slugify("???"), "skill");
  assert.ok(slugify("a".repeat(80)).length <= 40);
});

test("SKILL-4: invocation carries both the body and the arguments", () => {
  const invocation = parseInvocation("/tighten-bullets slides 4 to 9, keep the numbers", [skill]);
  assert.ok(invocation);
  assert.equal(invocation.skill.slug, "tighten-bullets");
  assert.equal(invocation.args, "slides 4 to 9, keep the numbers");

  const rendered = renderInvocation(invocation);
  assert.match(rendered, /<skill>/);
  assert.match(rendered, /the verb comes first/);
  assert.match(rendered, /slides 4 to 9, keep the numbers/);
});

test("a bare invocation says so rather than leaving the model guessing", () => {
  const invocation = parseInvocation("/tighten-bullets", [skill]);
  assert.ok(invocation);
  assert.equal(invocation.args, "");
  assert.match(renderInvocation(invocation), /passed no arguments/);
});

test("an unknown slash command is not an invocation", () => {
  assert.equal(parseInvocation("/nope do a thing", [skill]), null);
  assert.equal(parseInvocation("not a command", [skill]), null);
});

test("autocomplete matches on slug prefix and on name", () => {
  assert.deepEqual(matchSkills("/tigh", [skill]).map((s) => s.slug), ["tighten-bullets"]);
  assert.deepEqual(matchSkills("/bullets", [skill]).map((s) => s.slug), ["tighten-bullets"]);
  assert.deepEqual(matchSkills("/zzz", [skill]), []);
  assert.deepEqual(matchSkills("/", [skill]).length, 1);
});
