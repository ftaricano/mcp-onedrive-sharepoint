export function coerce(value: string | undefined): unknown {
  if (value === undefined) return true;
  if (value === "true") return true;
  if (value === "false") return false;
  if (value === "null") return null;
  if (/^-?\d+$/.test(value)) return Number(value);
  if (/^-?\d+\.\d+$/.test(value)) return Number(value);
  return value;
}

export interface ParsedCliArgs {
  parsed: Record<string, unknown>;
  rawFlagValues: Map<string, string>;
}

export function parseArgsDetailed(argv: string[]): ParsedCliArgs {
  const parsed: Record<string, unknown> = {};
  const rawFlagValues = new Map<string, string>();
  for (let i = 0; i < argv.length; i++) {
    const token = argv[i];
    if (!token.startsWith("--")) continue;

    const eqIdx = token.indexOf("=");
    if (eqIdx !== -1) {
      const key = token.slice(2, eqIdx);
      const rawValue = token.slice(eqIdx + 1);
      parsed[key] = coerce(rawValue);
      rawFlagValues.set(key, rawValue);
    } else {
      const key = token.slice(2);
      const next = argv[i + 1];
      if (next !== undefined && !next.startsWith("--")) {
        parsed[key] = coerce(next);
        rawFlagValues.set(key, next);
        i++;
      } else {
        parsed[key] = coerce("true");
        rawFlagValues.delete(key);
      }
    }
  }
  return { parsed, rawFlagValues };
}

export function parseArgs(argv: string[]): Record<string, unknown> {
  return parseArgsDetailed(argv).parsed;
}

export function buildArgs(
  parsed: Record<string, unknown>,
): Record<string, unknown> {
  const { json, ...rest } = parsed;
  if (typeof json === "string") {
    let payload: unknown;
    try {
      payload = JSON.parse(json);
    } catch (err) {
      throw new Error(`Invalid --json payload: ${(err as Error).message}`, {
        cause: err,
      });
    }
    if (
      payload === null ||
      typeof payload !== "object" ||
      Array.isArray(payload)
    ) {
      throw new Error("--json payload must be a JSON object");
    }
    return { ...(payload as Record<string, unknown>), ...rest };
  }
  return rest;
}

export function extractText(result: unknown): string {
  if (!result || typeof result !== "object") {
    return JSON.stringify(result, null, 2);
  }
  const r = result as { content?: unknown };
  if (Array.isArray(r.content)) {
    return r.content
      .map((c: unknown) => {
        const text = (c as { text?: unknown } | null | undefined)?.text;
        return typeof text === "string" ? text : JSON.stringify(c);
      })
      .join("\n");
  }
  return JSON.stringify(result, null, 2);
}
