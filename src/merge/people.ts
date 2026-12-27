import { isValidEmail, normalizeName } from "./engine";
import type { Recipient } from "./models";

function valueOf(recipient: Recipient, names: string[]): string {
  const column = Object.keys(recipient).find((key) => names.includes(normalizeName(key)));
  return column ? recipient[column].trim() : "";
}

/** The person's name from the usual column names, or an empty string when the list has none. */
export function personName(recipient: Recipient): string {
  const first = valueOf(recipient, ["firstname", "givenname"]);
  const last = valueOf(recipient, ["lastname", "surname", "familyname"]);
  return `${first} ${last}`.trim() || valueOf(recipient, ["fullname", "name"]);
}

/** Finds the email column by its name, or else by its contents. */
export function findEmailColumn(columns: string[], rows: Recipient[]): string {
  const named = columns.find((column) =>
    ["email", "emailaddress", "mail"].includes(normalizeName(column))
  );
  if (named) return named;
  const sample = rows.slice(0, 50);
  return (
    columns.find(
      (column) => sample.filter((row) => isValidEmail(row[column] ?? "")).length > sample.length / 2
    ) ?? ""
  );
}

/** Names a few fields and counts the rest, so messages stay readable. */
export function describeFields(fields: string[]): string {
  const shown = fields.slice(0, 3).map((field) => `{{${field}}}`);
  const rest = fields.length - shown.length;
  return `${shown.join(", ")}${rest ? ` and ${rest} more` : ""}`;
}
