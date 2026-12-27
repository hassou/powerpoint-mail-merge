/* global Blob, File, HTMLButtonElement, HTMLDialogElement, HTMLDivElement, HTMLIFrameElement, HTMLInputElement, HTMLParagraphElement, HTMLProgressElement, HTMLSelectElement, HTMLTableSectionElement, HTMLTextAreaElement, HTMLElement, Office, URL, document, fetch, localStorage, window */
import {
  applyFallbackValues,
  autoMapFields,
  isValidEmail,
  renderTemplate,
  scanPlaceholders,
} from "../merge/engine";
import { describeFields, findEmailColumn, personName } from "../merge/people";
import { importRecipients } from "../merge/importRecipients";
import type { FieldMapping, Recipient } from "../merge/models";
import type { PresentationScan } from "../powerpoint/presentationService";
import { HttpPdfGenerationService } from "../pdf/pdfService";
import type { IEmailService } from "../mail/emailService";
import type { OutlookAccount, OutlookEmailService } from "../mail/outlookEmailService";
import { renderEmailHtml, renderEmailSubject, sanitizeEmailHtml } from "../mail/emailTemplate";
import { runBatch } from "../mail/batchRunner";
import { BatchControl } from "../mail/batchControl";
import {
  findDeliveryRecord,
  getRetryableEmails,
  selectUnsent,
  type DeliveryRecord,
} from "../mail/deliveryLedger";

interface LedgerEntry extends DeliveryRecord {}

const LEDGER_KEY = "powerpoint-mail-merge-ledger-v1";
const CONFIG_KEY = "powerpoint-mail-merge-config-v1";
const GLOBALS_KEY = "powerpoint-mail-merge-globals-v1";
const PAGES = ["data", "fields", "email", "preview", "generate", "send"];
const KEEP_AWAKE_INTERVAL_MS = 2 * 60 * 1000;
const MESSAGE_KEY = "powerpoint-mail-merge-message-v1";
const DEFAULT_SUBJECT = "Your {{Workshop_name}} certificate";
const DEFAULT_GLOBAL_FIELDS = ["Sender_name"];

const state: {
  template?: Blob;
  templateId: string;
  scan?: PresentationScan;
  columns: string[];
  recipients: Recipient[];
  mappings: FieldMapping;
  batchValues: Record<string, string>;
  globalValues: Record<string, string>;
  settingsDraft?: Record<string, string>;
  emailColumn: string;
  emailService?: IEmailService;
  emailProvider: "outlook" | "graph";
  outlookService?: OutlookEmailService;
  generationControl?: BatchControl;
  sendControl?: BatchControl;
  showSendStatus?: () => void;
  sender: string;
  pdfPreviewUrl?: string;
} = {
  templateId: "",
  columns: [],
  recipients: [],
  mappings: {},
  batchValues: {},
  globalValues: {},
  emailColumn: "",
  emailProvider: "outlook",
  sender: "",
};

function element<T extends HTMLElement>(id: string): T {
  const target = document.getElementById(id);
  if (!target) throw new Error(`The task pane is missing its ${id} control.`);
  return target as T;
}

function storageRead<T>(key: string, fallback: T): T {
  try {
    const value = localStorage.getItem(key);
    return value ? (JSON.parse(value) as T) : fallback;
  } catch {
    return fallback;
  }
}

let noticeTimer: number | undefined;

function showNotice(message: string, isError = false): void {
  const notice = element<HTMLDivElement>("notice");
  notice.textContent = message;
  notice.classList.toggle("error", isError);
  notice.hidden = false;
  window.clearTimeout(noticeTimer);
  if (!isError) noticeTimer = window.setTimeout(hideNotice, 8000);
}

function hideNotice(): void {
  element("notice").hidden = true;
}

function setPage(name: string): void {
  document.querySelectorAll<HTMLButtonElement>(".step").forEach((button) => {
    const active = button.dataset.step === name;
    button.classList.toggle("active", active);
    if (active) button.setAttribute("aria-current", "step");
    else button.removeAttribute("aria-current");
  });
  document.querySelectorAll<HTMLElement>(".page").forEach((page) => {
    const active = page.dataset.page === name;
    page.hidden = !active;
    page.classList.toggle("active", active);
  });
  const position = PAGES.indexOf(name);
  element("nav-back").hidden = position === 0;
  element("nav-next").hidden = position === PAGES.length - 1;
  updateValidation();
  if (name === "preview") renderPreview();
  if (name === "email") fitEmail(element("email-editor"));
  hideNotice();
  window.scrollTo(0, 0);
}

function currentPage(): string {
  return document.querySelector<HTMLElement>(".step.active")?.dataset.step ?? PAGES[0];
}

function movePage(offset: number): void {
  setPage(PAGES[PAGES.indexOf(currentPage()) + offset] ?? currentPage());
}

/** Shrinks a wide email to the pane instead of making it scroll sideways. */
function fitEmail(box: HTMLElement): void {
  box.style.zoom = "1";
  box.style.height = "";
  if (!box.clientWidth || box.scrollWidth <= box.clientWidth) return;
  const height = box.offsetHeight;
  const zoom = Math.max(0.45, box.clientWidth / box.scrollWidth);
  box.style.zoom = String(zoom);
  if (box.id === "email-editor") box.style.height = `${height / zoom}px`;
}

function recipientName(recipient: Recipient): string {
  return personName(recipient) || recipient[state.emailColumn] || "Recipient";
}

function ledgerEntries(): LedgerEntry[] {
  return storageRead<LedgerEntry[]>(LEDGER_KEY, []);
}

function ledgerFor(email: string): LedgerEntry | undefined {
  return findDeliveryRecord(ledgerEntries(), state.templateId, email);
}

function saveLedgerEntry(entry: LedgerEntry): void {
  const ledger = ledgerEntries().filter(
    (item) =>
      !(
        item.templateId === entry.templateId &&
        item.email.toLocaleLowerCase() === entry.email.toLocaleLowerCase()
      )
  );
  ledger.push(entry);
  try {
    localStorage.setItem(LEDGER_KEY, JSON.stringify(ledger.slice(-5000)));
  } catch {
    showNotice(
      "Delivery completed, but this device could not save the duplicate-protection history.",
      true
    );
  }
}

function renderRecipientTable(): void {
  const head = element<HTMLTableSectionElement>("sample-head");
  const body = element<HTMLTableSectionElement>("sample-rows");
  head.replaceChildren();
  body.replaceChildren();
  if (!state.recipients.length) return;

  const headerRow = document.createElement("tr");
  state.columns.slice(0, 4).forEach((column) => {
    const cell = document.createElement("th");
    cell.textContent = column;
    headerRow.append(cell);
  });
  head.append(headerRow);
  state.recipients.slice(0, 4).forEach((recipient) => {
    const row = document.createElement("tr");
    state.columns.slice(0, 4).forEach((column) => {
      const cell = document.createElement("td");
      cell.textContent = recipient[column] ?? "";
      row.append(cell);
    });
    body.append(row);
  });
  const remainder = Math.max(0, state.columns.length - 4);
  if (remainder) element("data-summary").textContent += ` · ${remainder} more columns`;
}

function refreshSelect(
  select: HTMLSelectElement,
  placeholder: string,
  values: string[],
  selected = ""
): void {
  select.replaceChildren();
  const empty = document.createElement("option");
  empty.value = "";
  empty.textContent = placeholder;
  select.append(empty);
  values.forEach((value) => {
    const option = document.createElement("option");
    option.value = value;
    option.textContent = value;
    option.selected = value === selected;
    select.append(option);
  });
}

function renderMappings(): void {
  const container = element<HTMLDivElement>("field-mappings");
  container.replaceChildren();
  const inSlides = state.scan?.fields ?? [];
  const inEmail = emailFields();
  const emailOnly = inEmail.filter((field) => !inSlides.includes(field));
  const groups: Array<[string, string[], string]> = [
    [
      "In your slides",
      inSlides,
      state.scan
        ? "No fields were found. Add fields such as {{First_name}} to the slide text, then scan again."
        : "Scan your presentation on the Data step first.",
    ],
    ["Only in your email", emailOnly, "Your email uses no other fields."],
  ];
  for (const [title, fields, emptyText] of groups) {
    const heading = document.createElement("h3");
    heading.className = "task-heading";
    heading.textContent = title;
    container.append(heading);
    if (title === "Only in your email" && fields.length) {
      const note = document.createElement("p");
      note.className = "muted";
      note.textContent = "Needed for sending, not for PDFs.";
      container.append(note);
    }
    if (!fields.length) {
      const empty = document.createElement("p");
      empty.className = "empty-state";
      empty.textContent = emptyText;
      container.append(empty);
    }
    fields.forEach((field) =>
      container.append(createFieldRow(field, inSlides.includes(field) && inEmail.includes(field)))
    );
  }
  const malformed = element<HTMLDivElement>("malformed-fields");
  const malformedTokens = [
    ...(state.scan?.malformed ?? []),
    ...scanPlaceholders(element<HTMLInputElement>("subject-template").value).malformed,
    ...scanPlaceholders(emailBodyTemplate()).malformed,
  ];
  malformed.hidden = malformedTokens.length === 0;
  malformed.textContent = malformedTokens.length
    ? `Not recognized as a field: ${[...new Set(malformedTokens)].join(", ")}. Write fields like {{First_name}}.`
    : "";
}

function createFieldRow(field: string, alsoInEmail: boolean): HTMLElement {
  const row = document.createElement("div");
  row.className = "field-map-row";
  row.dataset.field = field;
  const name = document.createElement("div");
  name.className = "field-name";
  name.textContent = field.replace(/_/g, " ");
  const needed = document.createElement("span");
  needed.className = "needs-note";
  needed.textContent = "Needs a value";
  name.append(needed);
  if (alsoInEmail) {
    const shared = document.createElement("span");
    shared.className = "shared-note";
    shared.textContent = "Also in your email";
    name.append(shared);
  }

  const controls = document.createElement("div");
  controls.className = "mapping-control";
  const select = document.createElement("select");
  select.setAttribute("aria-label", `Where ${field} comes from`);
  const addOption = (value: string, text: string) => {
    const option = document.createElement("option");
    option.value = value;
    option.textContent = text;
    select.append(option);
  };
  const saved = (state.globalValues[field] ?? "").trim();
  addOption("manual", "Same for everyone");
  if (saved) addOption("saved", `Saved · ${saved}`);
  state.columns.forEach((column) => addOption(`column:${column}`, `Column · ${column}`));
  if (state.mappings[field]) select.value = `column:${state.mappings[field]}`;
  else if (saved && !Object.prototype.hasOwnProperty.call(state.batchValues, field))
    select.value = "saved";
  else select.value = "manual";

  const input = document.createElement("input");
  input.className = "input mapping-manual-value";
  input.value = state.batchValues[field] ?? "";
  input.placeholder = "Type a value";
  input.setAttribute("aria-label", `Value of ${field} for everyone`);
  input.hidden = select.value !== "manual";
  input.addEventListener("input", () => {
    state.batchValues[field] = input.value;
    updateValidation();
  });
  select.addEventListener("change", () => {
    delete state.mappings[field];
    delete state.batchValues[field];
    if (select.value.startsWith("column:"))
      state.mappings[field] = select.value.slice("column:".length);
    if (select.value === "manual") state.batchValues[field] = "";
    input.value = "";
    input.hidden = select.value !== "manual";
    if (!input.hidden) input.focus();
    updateValidation();
  });
  controls.append(select, input);
  row.append(name, controls);
  return row;
}

interface Readiness {
  /** Fields that have no value for anyone, so they need fixing on the Fields step. */
  emptySlideFields: string[];
  emptyFields: string[];
  pdfReady: number;
  emailReady: number;
  /** People who cannot be emailed for a reason of their own, such as a wrong address. */
  problems: string[];
}

function checkReadiness(): Readiness {
  const slideFields = state.scan?.fields ?? [];
  const fields = mergeFields();
  const people = state.recipients.map((recipient) => {
    const { recipient: values, mappings } = resolveRecipient(recipient);
    return {
      recipient,
      missing: unresolvedFields(values, mappings, fields),
      emailValid: isValidEmail(recipient[state.emailColumn] ?? ""),
    };
  });
  const fallback = getFallbackValues();
  const emptyFields = fields.filter((field) =>
    people.length
      ? people.every(({ missing }) => missing.includes(field))
      : !fallback[field]?.trim()
  );
  const problems = people.flatMap(({ recipient, missing, emailValid }, index) => {
    const own = missing.filter((field) => !emptyFields.includes(field));
    const reasons = [
      ...(emailValid || !state.emailColumn ? [] : ["the email address is missing or not valid"]),
      ...(own.length ? [`no value for ${describeFields(own)}`] : []),
    ];
    return reasons.length
      ? [`Row ${index + 2} (${recipientName(recipient)}): ${reasons.join(" and ")}`]
      : [];
  });
  return {
    emptyFields,
    emptySlideFields: emptyFields.filter((field) => slideFields.includes(field)),
    pdfReady: state.scan
      ? people.filter(({ missing }) => !missing.some((field) => slideFields.includes(field))).length
      : 0,
    emailReady: state.scan
      ? people.filter(({ missing, emailValid }) => emailValid && !missing.length).length
      : 0,
    problems,
  };
}

interface Blocker {
  text: string;
  page: string;
}

function setupBlockers(): Blocker[] {
  return [
    ...(state.recipients.length ? [] : [{ text: "Choose a list of people.", page: "data" }]),
    ...(state.scan ? [] : [{ text: "Scan your presentation.", page: "data" }]),
  ];
}

function renderBlockers(id: string, blockers: Blocker[]): void {
  element(id).replaceChildren(
    ...blockers.map(({ text, page }) => {
      const row = document.createElement("div");
      row.className = "blocker";
      const message = document.createElement("span");
      message.textContent = text;
      const fix = document.createElement("button");
      fix.type = "button";
      fix.className = "button secondary";
      fix.textContent = "Fix";
      fix.setAttribute("aria-label", `Fix: ${text}`);
      fix.addEventListener("click", () => setPage(page));
      row.append(message, fix);
      return row;
    })
  );
}

function people(count: number): string {
  return `${count} ${count === 1 ? "person" : "people"}`;
}

/** Matches fields to columns, leaving alone any field that already has a source. */
function matchNewFields(fields: string[]): void {
  const open = fields.filter(
    (field) =>
      !state.mappings[field] && !Object.prototype.hasOwnProperty.call(state.batchValues, field)
  );
  state.mappings = { ...state.mappings, ...autoMapFields(open, state.columns) };
}

function getFallbackValues(): Record<string, string> {
  // A shared value that was cleared stays empty instead of quietly using the saved one.
  return { ...state.globalValues, ...state.batchValues };
}

function resolveRecipient(recipient: Recipient): { recipient: Recipient; mappings: FieldMapping } {
  return applyFallbackValues(recipient, state.mappings, getFallbackValues());
}

function emailFields(): string[] {
  const subject = scanPlaceholders(element<HTMLInputElement>("subject-template").value).fields;
  const body = scanPlaceholders(emailBodyTemplate()).fields;
  return [...new Set([...subject, ...body])];
}

function mergeFields(): string[] {
  return [...new Set([...(state.scan?.fields ?? []), ...emailFields()])];
}

function refreshEmailFields(): void {
  renderMappings();
  updateValidation();
  renderPreview();
}

function updateValidation(): void {
  const ready = checkReadiness();
  const total = state.recipients.length;
  const setup = setupBlockers();
  const needValue = (fields: string[]) =>
    fields.length
      ? [{ text: `Fields without a value: ${describeFields(fields)}.`, page: "fields" }]
      : [];

  document.querySelectorAll<HTMLElement>(".field-map-row").forEach((row) => {
    row.classList.toggle("needs-value", ready.emptyFields.includes(row.dataset.field ?? ""));
  });
  const emptyCount = ready.emptyFields.length;
  element("validation-summary").textContent = emptyCount
    ? `${emptyCount} ${emptyCount === 1 ? "field needs" : "fields need"} a value.`
    : "Every field has a value.";

  const pdfBlockers = [...setup, ...needValue(ready.emptySlideFields)];
  renderBlockers("generate-blockers", pdfBlockers);
  const generate = element<HTMLButtonElement>("generate-pdfs");
  generate.textContent = ready.pdfReady
    ? `Create ${ready.pdfReady} PDF${ready.pdfReady === 1 ? "" : "s"}`
    : "Create PDFs";
  generate.disabled = !ready.pdfReady || Boolean(state.generationControl);

  const sendBlockers = [
    ...setup,
    ...(total && !state.emailColumn
      ? [{ text: "Choose the column with email addresses.", page: "fields" }]
      : []),
    ...needValue(ready.emptyFields),
    ...(state.emailService ? [] : [{ text: "Choose the account to send from.", page: "email" }]),
  ];
  const problems = state.scan && state.emailColumn ? ready.problems : [];
  renderBlockers("send-blockers", [
    ...sendBlockers,
    ...problems.slice(0, 3).map((text) => ({ text: `${text}.`, page: "data" })),
    ...(problems.length > 3
      ? [{ text: `${people(problems.length - 3)} more with similar problems.`, page: "data" }]
      : []),
  ]);
  element<HTMLButtonElement>("review-send").disabled =
    sendBlockers.length > 0 || !ready.emailReady || Boolean(state.sendControl);

  const done: Record<string, boolean> = {
    data: !setup.length,
    fields: !setup.length && !emptyCount && Boolean(state.emailColumn),
    email: Boolean(state.emailService),
  };
  document.querySelectorAll<HTMLElement>(".step").forEach((step, index) => {
    const complete = Boolean(done[step.dataset.step ?? ""]);
    step.classList.toggle("done", complete);
    const mark = step.querySelector("span");
    if (mark) mark.textContent = complete ? "✓" : String(index + 1);
    step.title = complete ? "Done" : "";
  });
  element("footer-status").textContent = total ? people(total) : "";
  element("send-count").textContent = String(total);
  element("send-valid").textContent = String(ready.emailReady);
  updateSendSummary();
}

function updateSendSummary(): void {
  const sent = state.recipients.length - recipientsInScope("unsent").length;
  element("send-duplicates").textContent = String(sent);
  element("send-from").textContent = state.sender || "Not chosen yet";
  element("send-subject").textContent = element<HTMLInputElement>("subject-template").value;
}

function updateRecipientOptions(): void {
  const labels = state.recipients.map(
    (recipient, index) => `${index + 1}. ${recipientName(recipient)}`
  );
  refreshSelect(
    element<HTMLSelectElement>("preview-recipient"),
    "Choose a person",
    labels,
    labels[0] ?? ""
  );
}

function selectedRecipient(): Recipient | undefined {
  const index = element<HTMLSelectElement>("preview-recipient").selectedIndex - 1;
  return index >= 0 ? state.recipients[index] : undefined;
}

function emailBodyTemplate(): string {
  const source = element<HTMLTextAreaElement>("email-source");
  return source.hidden ? element<HTMLDivElement>("email-editor").innerHTML : source.value;
}

let defaultMessage = "";
let replacedMessage: { subject: string; html: string } | undefined;

/** Keeps the subject and message for next time. */
function rememberMessage(): void {
  const message = {
    subject: element<HTMLInputElement>("subject-template").value,
    html: emailBodyTemplate(),
  };
  try {
    localStorage.setItem(MESSAGE_KEY, JSON.stringify(message));
  } catch {
    showNotice("This message is too large to be remembered for next time.", true);
  }
}

function showMessage(subject: string, html: string): void {
  const clean = sanitizeEmailHtml(html);
  element<HTMLInputElement>("subject-template").value = subject;
  element<HTMLDivElement>("email-editor").innerHTML = clean;
  element<HTMLTextAreaElement>("email-source").value = clean;
  matchNewFields(mergeFields());
  refreshEmailFields();
  fitEmail(element("email-editor"));
}

let rememberTimer: number | undefined;

function messageEdited(): void {
  refreshEmailFields();
  replacedMessage = undefined;
  element("default-message").textContent = "Use the default message";
  window.clearTimeout(rememberTimer);
  rememberTimer = window.setTimeout(rememberMessage, 500);
}

function switchDefaultMessage(): void {
  const undo = replacedMessage;
  replacedMessage = undo
    ? undefined
    : {
        subject: element<HTMLInputElement>("subject-template").value,
        html: emailBodyTemplate(),
      };
  showMessage(undo?.subject ?? DEFAULT_SUBJECT, undo?.html ?? defaultMessage);
  element("default-message").textContent = undo ? "Use the default message" : "Undo";
  rememberMessage();
}

async function loadEmailMessage(): Promise<void> {
  const url = new URL("assets/default-email-template.html", window.location.href);
  const response = await fetch(url);
  if (!response.ok) throw new Error("The default email template could not be loaded.");
  defaultMessage = await response.text();
  const saved = storageRead<{ subject?: string; html?: string }>(MESSAGE_KEY, {});
  showMessage(saved.subject ?? DEFAULT_SUBJECT, saved.html ?? defaultMessage);
}

function renderGlobalSettings(): void {
  const container = element<HTMLDivElement>("global-values");
  container.replaceChildren();
  for (const [field, value] of Object.entries(state.settingsDraft ?? state.globalValues)) {
    const row = document.createElement("div");
    row.className = "settings-value-row";
    const name = document.createElement("input");
    name.className = "input";
    name.value = field;
    name.readOnly = DEFAULT_GLOBAL_FIELDS.includes(field);
    name.dataset.globalName = "true";
    name.setAttribute("aria-label", "Global placeholder name");
    const input = document.createElement("input");
    input.className = "input";
    input.value = value;
    input.dataset.globalValue = "true";
    input.setAttribute("aria-label", `Global value for ${field}`);
    row.append(name, input);
    if (!DEFAULT_GLOBAL_FIELDS.includes(field)) {
      const remove = document.createElement("button");
      remove.className = "button secondary";
      remove.type = "button";
      remove.textContent = "Remove";
      remove.setAttribute("aria-label", `Remove global variable ${field}`);
      remove.addEventListener("click", () => row.remove());
      row.append(remove);
    } else {
      const spacer = document.createElement("span");
      row.append(spacer);
    }
    container.append(row);
  }
}

function addGlobalSetting(): void {
  // Keep what has been typed so far, because the rows are drawn again below.
  state.settingsDraft = Object.fromEntries(
    Array.from(document.querySelectorAll(".settings-value-row"), (row) => [
      row.querySelector<HTMLInputElement>("[data-global-name='true']")?.value ?? "",
      row.querySelector<HTMLInputElement>("[data-global-value='true']")?.value ?? "",
    ])
  );
  const baseName = "CustomField";
  let field = baseName;
  let suffix = 1;
  while (Object.prototype.hasOwnProperty.call(state.settingsDraft, field)) {
    suffix += 1;
    field = `${baseName}${suffix}`;
  }
  state.settingsDraft[field] = "";
  renderGlobalSettings();
  const names = document.querySelectorAll<HTMLInputElement>("[data-global-name='true']");
  names[names.length - 1]?.focus();
}

function saveGlobalSettings(): boolean {
  const values: Record<string, string> = {};
  const normalizedNames = new Set<string>();
  for (const row of Array.from(
    element<HTMLDivElement>("global-values").querySelectorAll<HTMLDivElement>(".settings-value-row")
  )) {
    const name =
      row.querySelector<HTMLInputElement>("[data-global-name='true']")?.value.trim() ?? "";
    const value = row.querySelector<HTMLInputElement>("[data-global-value='true']")?.value ?? "";
    if (!/^[A-Za-z][A-Za-z0-9_. -]*$/.test(name)) {
      showSettingsError(
        "Names must start with a letter and use only letters, numbers, spaces, dots, underscores, or hyphens."
      );
      return false;
    }
    const normalized = name.toLocaleLowerCase();
    if (normalizedNames.has(normalized)) {
      showSettingsError(`${name} is listed more than once.`);
      return false;
    }
    normalizedNames.add(normalized);
    values[name] = value.trim();
  }
  state.globalValues = values;
  state.settingsDraft = undefined;
  localStorage.setItem(GLOBALS_KEY, JSON.stringify(values));
  renderMappings();
  updateValidation();
  renderPreview();
  showNotice("Details saved.");
  return true;
}

function showSettingsError(message: string): void {
  element("settings-error").textContent = message;
  element("settings-error").hidden = false;
}

function renderPreview(): void {
  const recipient = selectedRecipient();
  const slides = element<HTMLDivElement>("slide-preview");
  const email = element<HTMLDivElement>("email-preview");
  const warnings = element<HTMLDivElement>("preview-warnings");
  slides.replaceChildren();
  email.replaceChildren();
  warnings.hidden = true;
  warnings.textContent = "";
  if (!recipient || !state.scan) {
    const empty = document.createElement("p");
    empty.className = "empty-state";
    empty.textContent = "Choose a list and scan your presentation first.";
    slides.append(empty);
    return;
  }
  const resolved = resolveRecipient(recipient);
  state.scan.slideTexts.forEach((text, index) => {
    const card = document.createElement("article");
    card.className = "slide-card";
    const title = document.createElement("h3");
    title.textContent = `Slide ${index + 1}`;
    const content = document.createElement("pre");
    content.textContent = renderTemplate(text, resolved.recipient, resolved.mappings);
    card.append(title, content);
    slides.append(card);
  });
  const subject = document.createElement("strong");
  const resolvedSubject = renderEmailSubject(
    element<HTMLInputElement>("subject-template").value,
    resolved.recipient,
    resolved.mappings
  );
  subject.textContent = resolvedSubject;
  const body = document.createElement("div");
  const resolvedBody = renderEmailHtml(emailBodyTemplate(), resolved.recipient, resolved.mappings);
  body.innerHTML = resolvedBody;
  email.append(subject, body);
  fitEmail(body);
  const unresolved = [
    ...state.scan.slideTexts.flatMap(
      (text) => scanPlaceholders(renderTemplate(text, resolved.recipient, resolved.mappings)).fields
    ),
    ...scanPlaceholders(resolvedSubject).fields,
    ...scanPlaceholders(resolvedBody).fields,
  ];
  if (unresolved.length) {
    warnings.hidden = false;
    warnings.textContent = `No value yet for ${describeFields([...new Set(unresolved)])}. Fill them in on the Fields step.`;
  }
}

function getPdfService(): HttpPdfGenerationService {
  return new HttpPdfGenerationService(element<HTMLInputElement>("pdf-service").value);
}

// The local service stops itself when idle, so an open pane tells it that it is still in use.
function keepPdfServiceAwake(): void {
  const url = element<HTMLInputElement>("pdf-service").value.trim().replace(/\/$/, "");
  if (url.startsWith("https://")) void fetch(`${url}/health`).catch(() => undefined);
}

function safeFileName(value: string): string {
  const normalized = value.normalize("NFKD").replace(/[\u0300-\u036f]/g, "");
  const safe = normalized
    .split("")
    .filter((character) => character.charCodeAt(0) >= 32)
    .join("")
    .replace(/[<>:"/\\|?*]/g, "_");
  return (
    safe
      .replace(/\s+/g, "_")
      .replace(/^\.+|\.+$/g, "")
      .slice(0, 100) || "Recipient"
  );
}

async function savePdf(blob: Blob, fileName: string): Promise<void> {
  // The desktop add-in provides its own way to save files; see src/desktop/officeShim.ts.
  const host = window as unknown as { mailMergeSave?: (file: Blob, name: string) => Promise<void> };
  if (host.mailMergeSave) await host.mailMergeSave(blob, fileName);
  else downloadBlob(blob, fileName);
}

function downloadBlob(blob: Blob, fileName: string): void {
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement("a");
  anchor.href = url;
  anchor.download = fileName;
  anchor.click();
  window.setTimeout(() => URL.revokeObjectURL(url), 30000);
}

async function importFile(file: File): Promise<void> {
  hideNotice();
  const imported = await importRecipients(file);
  // A corrected list keeps the choices already made. Only columns that are new get matched.
  const added = imported.columns.filter((column) => !state.columns.includes(column));
  const matched = autoMapFields(mergeFields(), added);
  Object.keys(matched).forEach((field) => delete state.batchValues[field]);
  const kept = Object.entries(state.mappings).filter(([, column]) =>
    imported.columns.includes(column)
  );
  state.mappings = { ...Object.fromEntries(kept), ...matched };
  if (!imported.columns.includes(state.emailColumn))
    state.emailColumn = findEmailColumn(imported.columns, imported.rows);
  state.columns = imported.columns;
  state.recipients = imported.rows;
  if (!state.sendControl) element("send-progress").hidden = true;
  if (!state.generationControl) element("generate-progress").hidden = true;
  if (!state.sendControl) element("send-results").replaceChildren();
  if (!state.generationControl) element("generated-results").replaceChildren();
  element("file-title").textContent = file.name;
  element("file-hint").textContent = "Choose a different list";
  element("file-drop").classList.add("loaded");
  element("data-summary").textContent =
    `${people(imported.rows.length)} · ${imported.columns.length} columns`;
  renderRecipientTable();
  refreshSelect(
    element<HTMLSelectElement>("email-column"),
    "Choose email column",
    state.columns,
    state.emailColumn
  );
  renderMappings();
  updateRecipientOptions();
  updateValidation();
  if (!state.emailColumn)
    showNotice("No email column was found. Choose it on the Fields step if you want to send.");
}

async function scanOpenPresentation(): Promise<void> {
  const button = element<HTMLButtonElement>("scan-template");
  button.disabled = true;
  button.textContent = "Scanning…";
  try {
    const { identifyPresentation, readOpenPresentation, scanPresentation } =
      await import("../powerpoint/presentationService.js");
    const template = await readOpenPresentation();
    const scan = await scanPresentation(template);
    state.template = template;
    state.templateId = await identifyPresentation(template);
    state.scan = scan;
    matchNewFields(scan.fields);
    renderMappings();
    updateRecipientOptions();
    updateValidation();
    element("scan-summary").textContent =
      `${scan.slideCount} slide${scan.slideCount === 1 ? "" : "s"} · ${scan.fields.length} field${scan.fields.length === 1 ? "" : "s"} found. Scan again if you edit the slides.`;
    if (state.recipients.length) setPage("fields");
  } catch (error) {
    showNotice(
      error instanceof Error ? error.message : "Could not scan the open presentation.",
      true
    );
  } finally {
    button.textContent = state.scan ? "Scan again" : "Scan open presentation";
    button.disabled = false;
  }
}

async function renderPreviewPdf(): Promise<void> {
  const recipient = selectedRecipient();
  if (!recipient || !state.template)
    throw new Error("Choose a list and scan your presentation first.");
  const { personalizePresentation } = await import("../powerpoint/presentationService.js");
  const resolved = resolveRecipient(recipient);
  const missing = unresolvedFields(resolved.recipient, resolved.mappings, state.scan?.fields ?? []);
  if (missing.length)
    throw new Error(
      `No value yet for ${describeFields(missing)}. Fill them in on the Fields step.`
    );
  const merged = await personalizePresentation(
    state.template,
    resolved.mappings,
    resolved.recipient
  );
  const pdf = await getPdfService().generatePdf(merged, safeFileName(recipientName(recipient)));
  if (state.pdfPreviewUrl) URL.revokeObjectURL(state.pdfPreviewUrl);
  state.pdfPreviewUrl = URL.createObjectURL(pdf);
  const frame = element<HTMLIFrameElement>("pdf-preview");
  frame.src = state.pdfPreviewUrl;
  frame.hidden = false;
}

async function generatePdfs(): Promise<void> {
  if (!state.template || !state.recipients.length)
    throw new Error("Scan a presentation and import recipients first.");
  const { personalizePresentation } = await import("../powerpoint/presentationService.js");
  const progress = element<HTMLDivElement>("generate-progress");
  const meter = element<HTMLProgressElement>("generate-meter");
  const status = element("generate-status");
  const results = element<HTMLDivElement>("generated-results");
  results.replaceChildren();
  progress.hidden = false;
  meter.value = 0;
  const button = element<HTMLButtonElement>("generate-pdfs");
  button.disabled = true;
  const control = new BatchControl();
  state.generationControl = control;
  const pauseButton = element<HTMLButtonElement>("pause-generation");
  const resumeButton = element<HTMLButtonElement>("resume-generation");
  const cancelButton = element<HTMLButtonElement>("cancel-generation");
  pauseButton.hidden = false;
  pauseButton.disabled = false;
  resumeButton.hidden = true;
  resumeButton.disabled = false;
  cancelButton.hidden = false;
  cancelButton.disabled = false;
  let completed = 0;
  let failures = 0;
  try {
    for (const recipient of state.recipients) {
      if (control.isPaused && !control.isCancelled) {
        status.textContent = `Paused · ${completed} of ${state.recipients.length} processed`;
      }
      const shouldContinue = await control.waitUntilResumed();
      if (!shouldContinue) break;
      const email = recipient[state.emailColumn] ?? "";
      const previous = ledgerFor(email);
      let fileName = "";
      let error: Error | undefined;
      try {
        const resolved = resolveRecipient(recipient);
        const missing = unresolvedFields(
          resolved.recipient,
          resolved.mappings,
          state.scan?.fields ?? []
        );
        if (missing.length) throw new Error(`No value for ${describeFields(missing)}.`);
        fileName = `${safeFileName(recipientName(recipient))}.pdf`;
        const pptx = await personalizePresentation(
          state.template!,
          resolved.mappings,
          resolved.recipient
        );
        const pdf = await getPdfService().generatePdf(pptx, fileName.replace(/\.pdf$/, ""));
        await savePdf(pdf, fileName);
      } catch (failure) {
        error =
          failure instanceof Error ? failure : new Error("This recipient could not be generated.");
        failures += 1;
      }
      completed += 1;
      // The history is kept per email address, so there is nothing to record without one.
      if (isValidEmail(email))
        saveLedgerEntry({
          templateId: state.templateId,
          recipient: recipientName(recipient),
          email,
          generationStatus: error ? "failed" : "generated",
          sendingStatus: previous?.sendingStatus,
          timestamp: new Date().toISOString(),
          ...(error ? { error: error.message } : {}),
        });
      meter.value = (completed / state.recipients.length) * 100;
      status.textContent = `${completed} / ${state.recipients.length} processed`;
      const result = document.createElement("div");
      result.className = `result-item${error ? " failed" : ""}`;
      result.textContent = `${recipientName(recipient)} · ${error ? error.message : fileName}`;
      results.prepend(result);
    }
    const remaining = state.recipients.length - completed;
    status.textContent = control.isCancelled
      ? `Cancelled · ${completed} processed · ${remaining} remaining · ${failures} failed`
      : `${completed - failures} PDFs saved in Downloads · ${failures} failed`;
  } finally {
    state.generationControl = undefined;
    pauseButton.hidden = true;
    resumeButton.hidden = true;
    cancelButton.hidden = true;
    updateValidation();
  }
}

function unresolvedFields(
  recipient: Recipient,
  mappings: FieldMapping,
  fields = mergeFields()
): string[] {
  return fields.filter((field) => {
    const column = mappings[field];
    return !column || !(recipient[column] ?? "").trim();
  });
}

async function connectGraph(): Promise<void> {
  const button = element<HTMLButtonElement>("connect-graph");
  button.disabled = true;
  try {
    const client = element<HTMLInputElement>("entra-client").value;
    const tenant = element<HTMLInputElement>("entra-tenant").value;
    const config = {
      client,
      tenant,
      pdf: element<HTMLInputElement>("pdf-service").value,
      provider: "graph",
    };
    localStorage.setItem(CONFIG_KEY, JSON.stringify(config));
    const { GraphEmailService } = await import("../mail/emailService.js");
    const service = new GraphEmailService(client, tenant);
    state.sender = await service.getSenderAddress();
    state.emailProvider = "graph";
    state.emailService = service;
    state.outlookService = undefined;
    element<HTMLSelectElement>("email-provider").value = "graph";
    renderEmailProvider();
    element("sender-address").textContent = `Signed in as ${state.sender}`;
    element("send-from").textContent = state.sender;
    updateValidation();
    showNotice(`Connected as ${state.sender}.`);
  } catch (error) {
    showNotice(
      error instanceof Error ? error.message : "Could not connect to Microsoft 365.",
      true
    );
  } finally {
    button.disabled = false;
  }
}

function renderOutlookAccounts(accounts: OutlookAccount[], selected: string): void {
  const select = element<HTMLSelectElement>("outlook-account");
  select.replaceChildren();
  accounts.forEach((account) => {
    const option = document.createElement("option");
    option.value = account.email;
    option.textContent =
      account.displayName === account.email
        ? account.email
        : `${account.displayName} · ${account.email}`;
    option.selected = account.email.toLocaleLowerCase() === selected.toLocaleLowerCase();
    select.append(option);
  });
}

async function connectOutlook(): Promise<void> {
  const button = element<HTMLButtonElement>("connect-outlook");
  button.disabled = true;
  try {
    const { OutlookEmailService } = await import("../mail/outlookEmailService.js");
    const service = new OutlookEmailService(element<HTMLInputElement>("pdf-service").value);
    const accounts = await service.getAccounts();
    state.outlookService = service;
    state.emailService = service;
    state.emailProvider = "outlook";
    element<HTMLSelectElement>("email-provider").value = "outlook";
    renderEmailProvider();
    const sender = await service.getSenderAddress();
    renderOutlookAccounts(accounts, sender);
    state.sender = sender;
    localStorage.setItem(
      CONFIG_KEY,
      JSON.stringify({ provider: "outlook", pdf: element<HTMLInputElement>("pdf-service").value })
    );
    updateValidation();
    element("outlook-account-row").hidden = false;
  } catch (error) {
    showNotice(
      error instanceof Error ? error.message : "Could not connect to classic Outlook.",
      true
    );
  } finally {
    button.disabled = false;
  }
}

async function sendTestEmail(): Promise<void> {
  const address = element<HTMLInputElement>("test-recipient").value.trim();
  if (!isValidEmail(address)) throw new Error("Enter a valid test recipient email address.");
  if (!state.emailService) throw new Error("Choose the account to send from first.");
  if (!state.template) throw new Error("Scan your presentation on the Data step first.");
  const button = element<HTMLButtonElement>("send-test-email");
  button.disabled = true;
  try {
    const { personalizePresentation } = await import("../powerpoint/presentationService.js");
    const source = selectedRecipient() ?? state.recipients[0] ?? {};
    const testData = { ...source };
    if (state.emailColumn) testData[state.emailColumn] = address;
    const resolved = resolveRecipient(testData);
    const emailField = mergeFields().find((field) => field.toLocaleLowerCase() === "email");
    if (emailField) {
      resolved.recipient[emailField] = address;
      resolved.mappings[emailField] = emailField;
    }
    const missing = unresolvedFields(resolved.recipient, resolved.mappings);
    if (missing.length)
      throw new Error(
        `No value yet for ${describeFields(missing)}. Fill them in on the Fields step.`
      );
    const pptx = await personalizePresentation(
      state.template,
      resolved.mappings,
      resolved.recipient
    );
    const attachment = await getPdfService().generatePdf(pptx, "Mail_Merge_Test");
    await state.emailService.sendEmail({
      recipient: address,
      subject: renderEmailSubject(
        element<HTMLInputElement>("subject-template").value,
        resolved.recipient,
        resolved.mappings
      ),
      htmlBody: renderEmailHtml(emailBodyTemplate(), resolved.recipient, resolved.mappings),
      attachment,
      attachmentName: "Mail_Merge_Test.pdf",
    });
    showNotice(`Test email sent to ${address}.`);
  } finally {
    button.disabled = false;
  }
}

function renderEmailProvider(): void {
  const provider = element<HTMLSelectElement>("email-provider").value;
  state.emailProvider = provider === "graph" ? "graph" : "outlook";
  element("outlook-settings").hidden = state.emailProvider !== "outlook";
  element("graph-settings").hidden = state.emailProvider !== "graph";
}

function reviewSend(): void {
  const total = state.recipients.length;
  const { emailReady } = checkReadiness();
  const unsent = sendableInScope("unsent").length;
  const failed = sendableInScope("failed").length;
  const alreadySent = total - recipientsInScope("unsent").length;
  const first = sendableInScope("all")[0];
  if (!first) return;
  const resolved = resolveRecipient(first);
  const subject = renderEmailSubject(
    element<HTMLInputElement>("subject-template").value,
    resolved.recipient,
    resolved.mappings
  );
  element("confirm-title").textContent =
    `Send ${emailReady} email${emailReady === 1 ? "" : "s"}, each with a PDF?`;
  if (alreadySent) element("confirm-title").textContent = "Who should get this email?";
  element("confirm-detail").replaceChildren(
    ...[
      ["From", state.sender],
      ["Subject", subject],
      ["Example", recipientName(first)],
    ].flatMap(([label, value]) => {
      const term = document.createElement("dt");
      term.textContent = label;
      const detail = document.createElement("dd");
      detail.textContent = value;
      return [term, detail];
    })
  );
  const skipped = element("confirm-skipped");
  skipped.hidden = emailReady === total;
  skipped.textContent = `${people(total - emailReady)} cannot be emailed because of a missing value or a wrong address.`;
  const duplicates = element("confirm-duplicates");
  duplicates.hidden = alreadySent === 0;
  duplicates.textContent = `${people(alreadySent)} already got this presentation.`;

  const allButton = element<HTMLButtonElement>("send-all");
  allButton.textContent = alreadySent
    ? "Send to everyone again"
    : `Send ${emailReady} email${emailReady === 1 ? "" : "s"}`;
  allButton.classList.toggle("primary", !alreadySent);
  allButton.classList.toggle("secondary", alreadySent > 0);
  const unsentButton = element<HTMLButtonElement>("send-unsent");
  unsentButton.hidden = !alreadySent || !unsent;
  unsentButton.textContent = `Send only unsent (${unsent})`;
  // Everyone who failed is also unsent, so one of the two choices is enough.
  element("send-failed").hidden = alreadySent > 0 || !failed;

  const dialog = element<HTMLDialogElement>("confirm-dialog");
  // Pressing Esc keeps the previous answer, which would send the last batch again.
  dialog.returnValue = "";
  dialog.showModal();
}

type SendScope = "all" | "failed" | "unsent";

function recipientsInScope(scope: SendScope): Recipient[] {
  const emailOf = (recipient: Recipient) => recipient[state.emailColumn] ?? "";
  if (scope === "unsent")
    return selectUnsent(state.recipients, emailOf, ledgerEntries(), state.templateId);
  if (scope === "failed") {
    const retryable = getRetryableEmails(ledgerEntries(), state.templateId);
    return state.recipients.filter((recipient) =>
      retryable.has(emailOf(recipient).trim().toLocaleLowerCase())
    );
  }
  return state.recipients;
}

/** People in the scope who have a valid address and a value for every field. */
function sendableInScope(scope: SendScope): Recipient[] {
  return recipientsInScope(scope).filter((recipient) => {
    const { recipient: values, mappings } = resolveRecipient(recipient);
    return (
      isValidEmail(recipient[state.emailColumn] ?? "") && !unresolvedFields(values, mappings).length
    );
  });
}

async function performSend(scope: SendScope): Promise<void> {
  if (state.sendControl) throw new Error("A send is already in progress.");
  if (!state.emailService || !state.template)
    throw new Error("Connect an email provider and scan a presentation before sending.");
  // The pane stays usable while sending is paused, so everything the batch needs is fixed here.
  const { emailService, template, templateId } = state;
  const subject = element<HTMLInputElement>("subject-template").value;
  const body = emailBodyTemplate();
  const jobs = sendableInScope(scope).map((recipient) => {
    const { recipient: values, mappings } = resolveRecipient(recipient);
    return {
      email: recipient[state.emailColumn] ?? "",
      label: recipientName(recipient),
      values,
      mappings,
      missing: unresolvedFields(values, mappings),
    };
  });
  if (!jobs.length) throw new Error("There is no one left to send to.");

  const control = new BatchControl();
  state.sendControl = control;
  const pauseButton = element<HTMLButtonElement>("pause-send");
  const resumeButton = element<HTMLButtonElement>("resume-send");
  const cancelButton = element<HTMLButtonElement>("cancel-send");
  pauseButton.hidden = false;
  resumeButton.hidden = true;
  cancelButton.hidden = false;
  [pauseButton, resumeButton, cancelButton].forEach((button) => (button.disabled = false));
  const locked = ["review-send", "email-provider", "outlook-account", "connect-outlook"].map((id) =>
    element<HTMLButtonElement | HTMLSelectElement>(id)
  );
  locked.forEach((item) => (item.disabled = true));
  const meter = element<HTMLProgressElement>("send-meter");
  const status = element("send-status");
  const results = element<HTMLDivElement>("send-results");
  results.replaceChildren();
  element("send-progress").hidden = false;
  meter.value = 0;
  let sent = 0;
  let failed = 0;
  let waiting = false;
  const showStatus = () => {
    const remaining = jobs.length - sent - failed;
    if (control.isCancelled) status.textContent = "Stopping after the emails already being sent…";
    else if (waiting) status.textContent = `Paused · ${sent} sent · ${remaining} remaining`;
    else if (control.isPaused) status.textContent = "Pausing after the emails already being sent…";
    else
      status.textContent = `${sent + failed} / ${jobs.length} completed · ${remaining} remaining`;
  };
  state.showSendStatus = showStatus;
  const mayContinue = async () => {
    if (!control.isPaused) return !control.isCancelled;
    waiting = true;
    showStatus();
    const shouldContinue = await control.waitUntilResumed();
    waiting = false;
    showStatus();
    return shouldContinue;
  };

  try {
    const { personalizePresentation } = await import("../powerpoint/presentationService.js");
    showStatus();
    await runBatch(
      jobs,
      2,
      async (job): Promise<"sent" | "stopped"> => {
        const { email, label, values, mappings, missing } = job;
        const record = (entry: Partial<LedgerEntry>) =>
          saveLedgerEntry({
            templateId,
            recipient: label,
            email,
            timestamp: new Date().toISOString(),
            ...entry,
          });
        const previous = findDeliveryRecord(ledgerEntries(), templateId, email);
        const fileName = `${safeFileName(label)}.pdf`;
        let pdf: Blob;
        try {
          if (!isValidEmail(email)) throw new Error("Invalid email address.");
          if (missing.length) throw new Error(`No value for ${describeFields(missing)}.`);
          const presentation = await personalizePresentation(template, mappings, values);
          pdf = await getPdfService().generatePdf(presentation, fileName.replace(/\.pdf$/, ""));
          record({ generationStatus: "generated", sendingStatus: previous?.sendingStatus });
        } catch (error) {
          record({
            generationStatus: "failed",
            sendingStatus: previous?.sendingStatus,
            error: error instanceof Error ? error.message : "PDF generation failed.",
          });
          throw error;
        }
        // Making the PDF takes a while, so this is the last chance to stop before the email leaves.
        if (!(await mayContinue())) return "stopped";
        try {
          await emailService.sendEmail({
            recipient: email,
            subject: renderEmailSubject(subject, values, mappings),
            htmlBody: renderEmailHtml(body, values, mappings),
            attachment: pdf,
            attachmentName: fileName,
          });
          record({ generationStatus: "generated", sendingStatus: "sent" });
        } catch (error) {
          record({
            generationStatus: "generated",
            sendingStatus: "failed",
            error: error instanceof Error ? error.message : "Email delivery failed.",
          });
          throw error;
        }
        return "sent";
      },
      (outcome) => {
        if (outcome.result === "stopped") return;
        if (outcome.error) failed += 1;
        else sent += 1;
        meter.value = ((sent + failed) / jobs.length) * 100;
        showStatus();
        const { email, label } = outcome.item;
        const row = document.createElement("div");
        row.className = `result-item${outcome.error ? " failed" : ""}`;
        row.textContent = `${outcome.error ? "Failed" : "Sent"} · ${label} · ${email}${outcome.error ? ` · ${outcome.error.message}` : ""}`;
        results.prepend(row);
        updateSendSummary();
      },
      mayContinue
    );
    const notSent = jobs.length - sent - failed;
    status.textContent = `${control.isCancelled ? "Cancelled · " : ""}${sent} sent · ${failed} failed${notSent ? ` · ${notSent} not sent. Use Review send to continue with them.` : ""}`;
  } finally {
    state.sendControl = undefined;
    state.showSendStatus = undefined;
    [pauseButton, resumeButton, cancelButton].forEach((button) => (button.hidden = true));
    locked.forEach((item) => (item.disabled = false));
    updateValidation();
  }
}

function setEditorMode(sourceMode: boolean): void {
  const editor = element<HTMLDivElement>("email-editor");
  const source = element<HTMLTextAreaElement>("email-source");
  if (sourceMode && source.hidden) source.value = editor.innerHTML;
  if (!sourceMode && !source.hidden) editor.innerHTML = sanitizeEmailHtml(source.value);
  source.hidden = !sourceMode;
  editor.hidden = sourceMode;
  fitEmail(editor);
  element("visual-mode").classList.toggle("selected", !sourceMode);
  element("html-mode").classList.toggle("selected", sourceMode);
  refreshEmailFields();
}

async function tryImport(file: File): Promise<void> {
  try {
    await importFile(file);
  } catch (error) {
    showNotice(error instanceof Error ? error.message : "Could not read this list.", true);
  }
}

function bindUi(): void {
  document
    .querySelectorAll<HTMLButtonElement>(".step")
    .forEach((button) =>
      button.addEventListener("click", () => setPage(button.dataset.step ?? "data"))
    );
  element<HTMLInputElement>("recipient-file").addEventListener("change", async (event) => {
    const input = event.currentTarget as HTMLInputElement;
    const file = input.files?.[0];
    if (file) await tryImport(file);
    // Lets the same file be chosen again after it has been corrected.
    input.value = "";
  });
  const drop = element("file-drop");
  document.addEventListener("dragover", (event) => event.preventDefault());
  document.addEventListener("drop", (event) => event.preventDefault());
  drop.addEventListener("dragover", () => drop.classList.add("dragging"));
  drop.addEventListener("dragleave", () => drop.classList.remove("dragging"));
  drop.addEventListener("drop", (event) => {
    drop.classList.remove("dragging");
    const file = event.dataTransfer?.files[0];
    if (file) void tryImport(file);
  });
  window.addEventListener("resize", () => fitEmail(element("email-editor")));
  element("nav-back").addEventListener("click", () => movePage(-1));
  element("nav-next").addEventListener("click", () => movePage(1));
  element("scan-template").addEventListener("click", scanOpenPresentation);
  element<HTMLSelectElement>("email-column").addEventListener("change", (event) => {
    state.emailColumn = (event.currentTarget as HTMLSelectElement).value;
    updateValidation();
  });
  element<HTMLSelectElement>("preview-recipient").addEventListener("change", renderPreview);
  element("preview-pdf").addEventListener("click", async () => {
    const button = element<HTMLButtonElement>("preview-pdf");
    button.disabled = true;
    button.textContent = "Creating the PDF…";
    hideNotice();
    try {
      await renderPreviewPdf();
    } catch (error) {
      showNotice(error instanceof Error ? error.message : "Could not create this PDF.", true);
    } finally {
      button.disabled = false;
      button.textContent = "Show the PDF";
    }
  });
  element("generate-pdfs").addEventListener("click", async () => {
    try {
      await generatePdfs();
    } catch (error) {
      showNotice(error instanceof Error ? error.message : "PDF generation failed.", true);
    }
  });
  element("pause-generation").addEventListener("click", () => {
    state.generationControl?.pause();
    element<HTMLButtonElement>("pause-generation").hidden = true;
    element<HTMLButtonElement>("resume-generation").hidden = false;
    element("generate-status").textContent = "Pausing after the current recipient finishes…";
  });
  element("resume-generation").addEventListener("click", () => {
    state.generationControl?.resume();
    element<HTMLButtonElement>("pause-generation").hidden = false;
    element<HTMLButtonElement>("resume-generation").hidden = true;
    element("generate-status").textContent = "Resuming PDF generation…";
  });
  element("cancel-generation").addEventListener("click", () => {
    state.generationControl?.cancel();
    element<HTMLButtonElement>("pause-generation").disabled = true;
    element<HTMLButtonElement>("resume-generation").disabled = true;
    element<HTMLButtonElement>("cancel-generation").disabled = true;
    element("generate-status").textContent = "Stopping after the current recipient…";
  });
  element("pause-send").addEventListener("click", () => {
    state.sendControl?.pause();
    element<HTMLButtonElement>("pause-send").hidden = true;
    element<HTMLButtonElement>("resume-send").hidden = false;
    state.showSendStatus?.();
  });
  element("resume-send").addEventListener("click", () => {
    state.sendControl?.resume();
    element<HTMLButtonElement>("pause-send").hidden = false;
    element<HTMLButtonElement>("resume-send").hidden = true;
  });
  element("cancel-send").addEventListener("click", () => {
    state.sendControl?.cancel();
    ["pause-send", "resume-send", "cancel-send"].forEach((id) => {
      element<HTMLButtonElement>(id).disabled = true;
    });
    state.showSendStatus?.();
  });
  element("connect-graph").addEventListener("click", connectGraph);
  element("connect-outlook").addEventListener("click", connectOutlook);
  element("send-test-email").addEventListener("click", async () => {
    try {
      await sendTestEmail();
    } catch (error) {
      showNotice(error instanceof Error ? error.message : "Could not send the test email.", true);
    }
  });
  element("settings-open").addEventListener("click", () => {
    state.settingsDraft = { ...state.globalValues };
    renderGlobalSettings();
    element("settings-error").hidden = true;
    const dialog = element<HTMLDialogElement>("settings-dialog");
    dialog.returnValue = "";
    dialog.showModal();
  });
  element("settings-cancel").addEventListener("click", () =>
    element<HTMLDialogElement>("settings-dialog").close("cancel")
  );
  element("add-global-value").addEventListener("click", addGlobalSetting);
  element<HTMLDialogElement>("settings-dialog").addEventListener("close", (event) => {
    if ((event.currentTarget as HTMLDialogElement).returnValue === "save") {
      if (!saveGlobalSettings()) element<HTMLDialogElement>("settings-dialog").showModal();
    } else {
      state.settingsDraft = undefined;
    }
  });
  element<HTMLSelectElement>("email-provider").addEventListener("change", () => {
    state.emailService = undefined;
    state.outlookService = undefined;
    state.sender = "";
    renderEmailProvider();
    element("sender-address").textContent = "";
    element("outlook-account-row").hidden = true;
    updateValidation();
  });
  element<HTMLSelectElement>("outlook-account").addEventListener("change", (event) => {
    const account = (event.currentTarget as HTMLSelectElement).value;
    state.outlookService?.selectAccount(account);
    state.sender = account;
    updateSendSummary();
  });
  element("review-send").addEventListener("click", reviewSend);
  element<HTMLDialogElement>("confirm-dialog").addEventListener("close", async (event) => {
    const result = (event.currentTarget as HTMLDialogElement).returnValue;
    if (result !== "all" && result !== "failed" && result !== "unsent") return;
    try {
      await performSend(result);
    } catch (error) {
      showNotice(error instanceof Error ? error.message : "Sending failed.", true);
    }
  });
  element("visual-mode").addEventListener("click", () => setEditorMode(false));
  element("html-mode").addEventListener("click", () => setEditorMode(true));
  document.querySelectorAll<HTMLButtonElement>("[data-format]").forEach((button) =>
    button.addEventListener("click", () => {
      const format = button.dataset.format;
      if (format) document.execCommand(format, false);
      element("email-editor").focus();
    })
  );
  element<HTMLInputElement>("subject-template").addEventListener("input", messageEdited);
  element<HTMLDivElement>("email-editor").addEventListener("input", messageEdited);
  element<HTMLTextAreaElement>("email-source").addEventListener("input", messageEdited);
  element("default-message").addEventListener("click", switchDefaultMessage);

  const savedGlobals = storageRead<Record<string, string>>(GLOBALS_KEY, {});
  state.globalValues = Object.fromEntries(
    [...new Set([...DEFAULT_GLOBAL_FIELDS, ...Object.keys(savedGlobals)])].map((field) => [
      field,
      savedGlobals[field] ?? "",
    ])
  );
  renderGlobalSettings();
  const config = storageRead<{ client?: string; tenant?: string; pdf?: string; provider?: string }>(
    CONFIG_KEY,
    {}
  );
  element<HTMLInputElement>("entra-client").value = config.client ?? "";
  element<HTMLInputElement>("entra-tenant").value = config.tenant ?? "";
  element<HTMLInputElement>("pdf-service").value = config.pdf ?? "https://localhost:49443";
  element<HTMLSelectElement>("email-provider").value =
    config.provider === "graph" ? "graph" : "outlook";
  renderEmailProvider();
  setPage("data");
  void loadEmailMessage().catch((error) => {
    showNotice(
      error instanceof Error ? error.message : "Could not load the sample email template.",
      true
    );
  });
}

Office.onReady((info) => {
  if (info.host !== Office.HostType.PowerPoint) {
    element("sideload-msg").hidden = false;
    return;
  }
  element("app-body").hidden = false;
  bindUi();
  keepPdfServiceAwake();
  window.setInterval(keepPdfServiceAwake, KEEP_AWAKE_INTERVAL_MS);
});
