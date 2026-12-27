import DOMPurify from "dompurify";
import { renderTemplate } from "../merge/engine";
import type { FieldMapping, Recipient } from "../merge/models";

export function renderEmailSubject(
  template: string,
  recipient: Recipient,
  mappings: FieldMapping
): string {
  return renderTemplate(template, recipient, mappings);
}

export function sanitizeEmailHtml(value: string): string {
  return DOMPurify.sanitize(value, { USE_PROFILES: { html: true } });
}

export function renderEmailHtml(
  template: string,
  recipient: Recipient,
  mappings: FieldMapping
): string {
  return sanitizeEmailHtml(renderTemplate(template, recipient, mappings));
}
