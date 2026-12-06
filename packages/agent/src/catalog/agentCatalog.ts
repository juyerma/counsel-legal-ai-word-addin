import fs from "node:fs";
import path from "node:path";
import { AgentInfo } from "@counsel/shared";
import { parse } from "yaml";
import { z } from "zod";

function regexError(source: string): string | undefined {
  try {
    new RegExp(source, "u");
    return undefined;
  } catch (error) {
    return (error as Error).message;
  }
}

/**
 * `match` is a JS regex source compiled with flag "u". Capture group 1, if present, is the text to change;
 * otherwise the whole match is.
 */
export const MockRule = z
  .strictObject({
    id: z.string().min(1),
    kind: z.enum(["edit", "flag"]).default("edit"),
    title: z.string().min(1),
    match: z.string().min(1),
    replace: z.string().optional(),
    rationale: z.string(),
    sourceQuote: z.string().optional(),
  })
  .superRefine((rule, ctx) => {
    const error = regexError(rule.match);
    if (error !== undefined) ctx.addIssue({ code: "custom", path: ["match"], message: error });
    if (rule.kind === "edit" && rule.replace === undefined) {
      ctx.addIssue({ code: "custom", path: ["replace"], message: "An edit rule needs `replace`." });
    }
  });
export type MockRule = z.infer<typeof MockRule>;

/** `steps`, `answer` and `noFindings` may use `{paragraphs}`, `{source}`, `{matter}` and `{count}`. */
export const MockScript = z
  .strictObject({
    steps: z.array(z.string().min(1)).min(1),
    answer: z.string().min(1),
    noFindings: z.string().min(1),
    rules: z.array(MockRule),
  })
  .superRefine((script, ctx) => {
    const seen = new Set<string>();
    script.rules.forEach((rule, index) => {
      if (seen.has(rule.id)) {
        ctx.addIssue({ code: "custom", path: ["rules", index, "id"], message: `Duplicate rule id "${rule.id}".` });
      }
      seen.add(rule.id);
    });
  });
export type MockScript = z.infer<typeof MockScript>;

export type AgentDefinition = AgentInfo & { mock?: MockScript };

// Strict, so a misspelt key fails startup instead of being silently dropped.
const AgentFile = z.strictObject({ ...AgentInfo.shape, id: z.string().min(1), mock: MockScript.optional() });

export interface AgentCatalog {
  /** Every agent, in file-name order, without its mock script. */
  list(): AgentInfo[];
  get(id: string): AgentDefinition | undefined;
}

function readAgentFile(file: string, name: string): AgentDefinition {
  let data: unknown;
  try {
    data = parse(fs.readFileSync(file, "utf8"));
  } catch (error) {
    throw new Error(`Agent file ${name} is not valid YAML: ${(error as Error).message}`, { cause: error });
  }
  const result = AgentFile.safeParse(data);
  if (!result.success) throw new Error(`Agent file ${name} is invalid:\n${z.prettifyError(result.error)}`);
  return result.data;
}

/** Loads every `*.yaml` in `dir`; a malformed or invalid file throws an error naming it. */
export function loadAgentCatalog(dir: string): AgentCatalog {
  const names = fs
    .readdirSync(dir, { withFileTypes: true })
    .filter((entry) => entry.isFile() && entry.name.endsWith(".yaml"))
    .map((entry) => entry.name)
    .sort();

  const agents = new Map<string, AgentDefinition>();
  const fileOf = new Map<string, string>();
  for (const name of names) {
    const agent = readAgentFile(path.join(dir, name), name);
    const previous = fileOf.get(agent.id);
    if (previous !== undefined) {
      throw new Error(`Agent files ${previous} and ${name} both define the id "${agent.id}".`);
    }
    agents.set(agent.id, agent);
    fileOf.set(agent.id, name);
  }

  // AgentInfo strips unknown keys, so the listed agents leave out `mock`.
  const infos = [...agents.values()].map((agent) => AgentInfo.parse(agent));
  return {
    list: () => [...infos],
    get: (id) => agents.get(id),
  };
}
