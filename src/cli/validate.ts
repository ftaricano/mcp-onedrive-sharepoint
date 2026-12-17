import { redactDiagnostic } from "../utils/redaction.js";
import {
  SchemaLike,
  redactArgumentValue,
  resolveCliAliases,
  valuesEqual,
} from "./aliases.js";

export interface ToolSchemaTarget {
  name: string;
  inputSchema: SchemaLike;
}

export interface ValidationResult {
  valid: boolean;
  args: Record<string, unknown>;
  errors: string[];
}

interface PropertySchema {
  type?: string | readonly string[];
  enum?: readonly unknown[];
}

function levenshtein(a: string, b: string): number {
  if (a === b) return 0;
  if (a.length === 0) return b.length;
  if (b.length === 0) return a.length;

  let prev = Array.from({ length: b.length + 1 }, (_, i) => i);
  let curr = new Array<number>(b.length + 1);

  for (let i = 1; i <= a.length; i++) {
    curr[0] = i;
    for (let j = 1; j <= b.length; j++) {
      const cost = a[i - 1] === b[j - 1] ? 0 : 1;
      curr[j] = Math.min(prev[j] + 1, curr[j - 1] + 1, prev[j - 1] + cost);
    }
    [prev, curr] = [curr, prev];
  }

  return prev[b.length];
}

function findSuggestedProperty(
  unknownKey: string,
  knownKeys: readonly string[],
): string | null {
  const lowerUnknown = unknownKey.toLowerCase();

  for (const candidate of knownKeys) {
    if (candidate.toLowerCase() === lowerUnknown) {
      return candidate;
    }
  }

  let best: { key: string; ciDist: number; exactDist: number } | null = null;
  for (const candidate of knownKeys) {
    const ciDist = levenshtein(lowerUnknown, candidate.toLowerCase());
    if (ciDist > 2) continue;
    const exactDist = levenshtein(unknownKey, candidate);
    if (
      !best ||
      ciDist < best.ciDist ||
      (ciDist === best.ciDist && exactDist < best.exactDist) ||
      (ciDist === best.ciDist &&
        exactDist === best.exactDist &&
        candidate < best.key)
    ) {
      best = { key: candidate, ciDist, exactDist };
    }
  }

  return best?.key ?? null;
}

function matchesSchemaType(expectedType: string, value: unknown): boolean {
  switch (expectedType) {
    case "string":
      return typeof value === "string";
    case "number":
      return typeof value === "number" && Number.isFinite(value);
    case "integer":
      return typeof value === "number" && Number.isInteger(value);
    case "boolean":
      return typeof value === "boolean";
    case "array":
      return Array.isArray(value);
    case "object":
      return (
        typeof value === "object" && value !== null && !Array.isArray(value)
      );
    case "null":
      return value === null;
    default:
      return false;
  }
}

function describeValueType(value: unknown): string {
  if (value === null) return "null";
  if (Array.isArray(value)) return "array";
  if (typeof value === "number") {
    if (Number.isNaN(value)) return "NaN";
    if (!Number.isFinite(value)) return "non-finite number";
    return "number";
  }
  return typeof value;
}

export interface ValidateToolArgsOptions {
  rawFlagValues?: ReadonlyMap<string, string>;
}

export function validateToolArgs(
  tool: ToolSchemaTarget,
  rawArgs: Record<string, unknown>,
  options?: ValidateToolArgsOptions,
): ValidationResult {
  const { args, errors } = resolveCliAliases(
    tool.name,
    tool.inputSchema,
    rawArgs,
    options?.rawFlagValues,
  );
  const properties = tool.inputSchema.properties ?? {};
  const knownKeys = Object.keys(properties);
  const required = tool.inputSchema.required ?? [];

  for (const [key, value] of Object.entries(args)) {
    if (value === undefined) continue;
    if (!Object.hasOwn(properties, key)) {
      const suggestion = findSuggestedProperty(key, knownKeys);
      const safeKey = redactDiagnostic(key);
      errors.push(
        suggestion
          ? `Unknown argument "--${safeKey}". Did you mean "--${suggestion}"?`
          : `Unknown argument "--${safeKey}"`,
      );
    }
  }

  for (const reqKey of required) {
    if (!Object.hasOwn(args, reqKey) || args[reqKey] === undefined) {
      errors.push(`Missing required argument "--${reqKey}"`);
    }
  }

  for (const [key, value] of Object.entries(args)) {
    if (value === undefined || !Object.hasOwn(properties, key)) continue;

    const propSchema = properties[key] as PropertySchema;
    if (propSchema.type !== undefined) {
      const expectedTypes = Array.isArray(propSchema.type)
        ? propSchema.type
        : [propSchema.type];
      const typeMatches = expectedTypes.some((t) =>
        matchesSchemaType(t, value),
      );
      if (!typeMatches) {
        errors.push(
          `Invalid type for "--${key}": expected ${expectedTypes.join(" | ")}, got ${describeValueType(value)} (${redactArgumentValue(key, value)})`,
        );
        continue;
      }
    }

    if (Array.isArray(propSchema.enum)) {
      const allowed = propSchema.enum.some((entry) =>
        valuesEqual(entry, value),
      );
      if (!allowed) {
        const choices = propSchema.enum.map((v) => JSON.stringify(v)).join(", ");
        errors.push(
          `Invalid value for "--${key}": ${redactArgumentValue(key, value)} is not allowed. Expected one of: ${choices}`,
        );
      }
    }
  }

  return {
    valid: errors.length === 0,
    args,
    errors,
  };
}

export function formatValidationErrors(
  toolName: string,
  errors: readonly string[],
): string {
  const safeTool = redactDiagnostic(toolName);
  const lines = [
    `Invalid arguments for "${safeTool}":`,
    ...errors.map((err) => `  - ${err}`),
    `Run "ods schema ${safeTool}" to inspect the accepted arguments.`,
  ];
  return lines.join("\n");
}
