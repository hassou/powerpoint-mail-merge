import { isValidEmail, resolveField } from "./engine";
import type { FieldMapping, Recipient, RecipientIssue } from "./models";

export function validateRecipients(
  rows: Recipient[],
  fields: string[],
  mappings: FieldMapping,
  emailColumn: string,
  fallbackValues: Record<string, string> = {}
): RecipientIssue[] {
  const issues: RecipientIssue[] = [];
  rows.forEach((recipient, index) => {
    const email = recipient[emailColumn] ?? "";
    if (!isValidEmail(email))
      issues.push({ row: index + 1, message: "Enter a valid email address." });
    for (const field of fields) {
      const value = resolveField(field, recipient, mappings);
      const fallback = fallbackValues[field]?.trim();
      if (!mappings[field] && !fallback) {
        issues.push({ row: index + 1, message: `Map the {{${field}}} field to a column.` });
      } else if ((!value || value === "") && !fallback) {
        issues.push({ row: index + 1, message: `A value is missing for {{${field}}}.` });
      }
    }
  });
  return issues;
}
