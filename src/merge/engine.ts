import type { FieldMapping, PlaceholderScan, Recipient } from "./models";

const PLACEHOLDER_PATTERN = /\{\{\s*([A-Za-z][A-Za-z0-9_. -]*)\s*\}\}/g;

export function scanPlaceholders(value: string): PlaceholderScan {
  const fields = new Set<string>();
  let match: RegExpExecArray | null;
  PLACEHOLDER_PATTERN.lastIndex = 0;
  while ((match = PLACEHOLDER_PATTERN.exec(value)) !== null) {
    fields.add(match[1].trim());
  }

  const remainder = value.replace(PLACEHOLDER_PATTERN, "");
  const malformed = [...remainder.matchAll(/\{\{|\}\}|\{[^{}]*\}/g)].map(([token]) => token);
  return { fields: [...fields], malformed: [...new Set(malformed)] };
}

export function resolveField(
  field: string,
  recipient: Recipient,
  mappings: FieldMapping
): string | undefined {
  const column = mappings[field];
  if (!column || !Object.prototype.hasOwnProperty.call(recipient, column)) return undefined;
  return recipient[column];
}

export function applyFallbackValues(
  recipient: Recipient,
  mappings: FieldMapping,
  fallbackValues: Record<string, string>
): { recipient: Recipient; mappings: FieldMapping } {
  const resolvedRecipient = { ...recipient };
  const resolvedMappings = { ...mappings };
  for (const [field, fallback] of Object.entries(fallbackValues)) {
    const column = resolvedMappings[field];
    if (column && (resolvedRecipient[column] ?? "").trim()) continue;
    if (!fallback.trim()) continue;
    // A key no list can contain, so a shared value never replaces a column of the same name.
    const key = `\u0000${field}`;
    resolvedRecipient[key] = fallback;
    resolvedMappings[field] = key;
  }
  return { recipient: resolvedRecipient, mappings: resolvedMappings };
}

export function renderTemplate(
  template: string,
  recipient: Recipient,
  mappings: FieldMapping
): string {
  return template.replace(PLACEHOLDER_PATTERN, (token, field: string) => {
    const value = resolveField(field.trim(), recipient, mappings);
    return value ?? token;
  });
}

/** Ignores capitals, spaces, and separators, so First_name and "First Name" are the same. */
export function normalizeName(name: string): string {
  return name.toLocaleLowerCase().replace(/[\s_.-]/g, "");
}

export function autoMapFields(fields: string[], columns: string[]): FieldMapping {
  return Object.fromEntries(
    fields.flatMap((field) => {
      const exact = columns.find(
        (column) => column.trim().toLocaleLowerCase() === field.trim().toLocaleLowerCase()
      );
      const column =
        exact ?? columns.find((candidate) => normalizeName(candidate) === normalizeName(field));
      return column ? [[field, column]] : [];
    })
  );
}

export function isValidEmail(email: string): boolean {
  return /^[^\s@<>]+@[^\s@<>]+\.[^\s@<>]+$/.test(email.trim());
}
