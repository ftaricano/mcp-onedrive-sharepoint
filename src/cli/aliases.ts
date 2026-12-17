import { redactDiagnostic, redactSensitive } from "../utils/redaction.js";

export interface SchemaLike {
  properties?: Record<string, object>;
  required?: readonly string[];
}

export interface AliasResolutionResult {
  args: Record<string, unknown>;
  errors: string[];
}

function setOwn(
  target: Record<string, unknown>,
  key: string,
  value: unknown,
): void {
  Object.defineProperty(target, key, {
    value,
    enumerable: true,
    writable: true,
    configurable: true,
  });
}

export function valuesEqual(a: unknown, b: unknown): boolean {
  if (Object.is(a, b)) return true;
  if (typeof a !== typeof b || a === null || b === null) return false;
  if (Array.isArray(a) && Array.isArray(b)) {
    return (
      a.length === b.length && a.every((item, i) => valuesEqual(item, b[i]))
    );
  }
  if (
    typeof a === "object" &&
    typeof b === "object" &&
    !Array.isArray(a) &&
    !Array.isArray(b)
  ) {
    const aObj = a as Record<string, unknown>;
    const bObj = b as Record<string, unknown>;
    const aKeys = Object.keys(aObj);
    const bKeys = Object.keys(bObj);
    if (aKeys.length !== bKeys.length) return false;
    return aKeys.every(
      (k) => Object.hasOwn(bObj, k) && valuesEqual(aObj[k], bObj[k]),
    );
  }
  return false;
}

export function redactArgumentValue(key: string, value: unknown): string {
  const holder: Record<string, unknown> = {};
  setOwn(holder, key, value);
  const redacted = redactSensitive(holder, false) as Record<string, unknown>;
  const maskedValue = Object.getOwnPropertyDescriptor(redacted, key)?.value;
  const diagnostic = redactDiagnostic(maskedValue);
  return typeof maskedValue === "string"
    ? JSON.stringify(diagnostic)
    : diagnostic;
}

function resolveAliasTarget(
  toolName: string,
  properties: Record<string, object>,
  key: string,
): string | null {
  if (Object.hasOwn(properties, key)) {
    return key;
  }

  switch (key) {
    case "path": {
      if (
        (toolName === "upload_file" || toolName === "sync_folder") &&
        Object.hasOwn(properties, "remotePath")
      ) {
        return "remotePath";
      }
      if (
        toolName === "download_file" &&
        Object.hasOwn(properties, "filePath")
      ) {
        return "filePath";
      }
      if (
        toolName === "create_folder" &&
        Object.hasOwn(properties, "parentPath")
      ) {
        return "parentPath";
      }
      if (Object.hasOwn(properties, "itemPath")) {
        return "itemPath";
      }
      return null;
    }
    case "id": {
      if (Object.hasOwn(properties, "fileId")) return "fileId";
      if (Object.hasOwn(properties, "itemId")) return "itemId";
      return null;
    }
    case "out":
      return Object.hasOwn(properties, "outputPath") ? "outputPath" : null;
    case "in":
    case "file":
      return Object.hasOwn(properties, "localPath") ? "localPath" : null;
    default:
      return null;
  }
}

function expectsStringType(propSchema: object): boolean {
  const type = (propSchema as { type?: unknown }).type;
  return (
    type === "string" ||
    (Array.isArray(type) && type.length === 1 && type[0] === "string")
  );
}

export function resolveCliAliases(
  toolName: string,
  schema: SchemaLike,
  rawArgs: Record<string, unknown>,
  rawFlagValues?: ReadonlyMap<string, string>,
): AliasResolutionResult {
  const properties = schema.properties ?? {};
  const resolved: Record<string, unknown> = {};
  const sources = new Map<string, { key: string; value: unknown }>();
  const errors: string[] = [];

  for (const [key, value] of Object.entries(rawArgs)) {
    if (value === undefined) continue;

    const target = resolveAliasTarget(toolName, properties, key) ?? key;
    const rawFlagValue = rawFlagValues?.get(key);
    const effectiveValue =
      rawFlagValue !== undefined &&
      Object.hasOwn(properties, target) &&
      expectsStringType(properties[target])
        ? rawFlagValue
        : value;

    const existing = sources.get(target);
    if (existing !== undefined) {
      if (!valuesEqual(existing.value, effectiveValue)) {
        errors.push(
          `Conflicting arguments for "--${target}": "--${redactDiagnostic(existing.key)}" (${redactArgumentValue(target, existing.value)}) and "--${redactDiagnostic(key)}" (${redactArgumentValue(target, effectiveValue)}) have different values`,
        );
      }
      continue;
    }

    sources.set(target, { key, value: effectiveValue });
    setOwn(resolved, target, effectiveValue);
  }

  return { args: resolved, errors };
}
