import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import { resolve } from "node:path";
import { test } from "node:test";
import JSZip from "jszip";
import * as XLSX from "xlsx";
import { applyFallbackValues, autoMapFields, isValidEmail, renderTemplate, scanPlaceholders } from "../src/merge/engine";
import { extractInlineImages } from "../src/mail/inlineImages";
import { describeFields, findEmailColumn, personName } from "../src/merge/people";
import { importRecipients } from "../src/merge/importRecipients";
import { validateRecipients } from "../src/merge/validation";
import { runBatch } from "../src/mail/batchRunner";
import { BatchControl } from "../src/mail/batchControl";
import { findDeliveryRecord, getRetryableEmails, selectUnsent } from "../src/mail/deliveryLedger";
import { OutlookEmailService } from "../src/mail/outlookEmailService";
import { identifyPresentation, replaceTextRuns, sliceDataToBytes } from "../src/powerpoint/presentationService";

test("scans distinct supported placeholders and reports malformed syntax", () => {
  const result = scanPlaceholders("Hi {{FirstName}}, {{FirstName}} at {{Company}}; bad {Field} and {{");
  assert.deepEqual(result.fields, ["FirstName", "Company"]);
  assert.deepEqual(result.malformed, ["{Field}", "{{"]);
});

test("auto maps columns without case sensitivity and preserves explicit rendering", () => {
  const mappings = autoMapFields(["FirstName", "Company"], ["firstname", "Organization"]);
  assert.deepEqual(mappings, { FirstName: "firstname" });
  assert.equal(renderTemplate("Hello {{FirstName}} at {{Company}}", { firstname: "John" }, mappings), "Hello John at {{Company}}");
});

test("validates missing fields and malformed recipient email addresses", () => {
  assert.equal(isValidEmail("person@example.com"), true);
  assert.equal(isValidEmail("not-an-address"), false);
  const issues = validateRecipients(
    [{ FirstName: "John", Email: "invalid" }, { FirstName: "", Email: "sara@example.com" }],
    ["FirstName", "Company"],
    { FirstName: "FirstName" },
    "Email"
  );
  assert.equal(issues.some((issue) => issue.row === 1 && issue.message.includes("valid email")), true);
  assert.equal(issues.some((issue) => issue.row === 1 && issue.message.includes("Company")), true);
  assert.equal(issues.some((issue) => issue.row === 2 && issue.message.includes("FirstName")), true);
});

test("imports CSV rows using the first row as unique column names", async () => {
  const file = new File(["FirstName,Email\nJohn,john@example.com\nSarah,sarah@example.com"], "recipients.csv", { type: "text/csv" });
  const imported = await importRecipients(file);
  assert.deepEqual(imported.columns, ["FirstName", "Email"]);
  assert.deepEqual(imported.rows, [
    { FirstName: "John", Email: "john@example.com" },
    { FirstName: "Sarah", Email: "sarah@example.com" },
  ]);
});

test("imports accented names from UTF-8 and Windows-1252 CSV files", async () => {
  const csv = "Name,Email\nZoë,zoe@example.com\n";
  const utf8 = new TextEncoder().encode(csv);
  const windows1252 = Uint8Array.from([...csv].map((character) => character.charCodeAt(0)));
  for (const bytes of [utf8, new Uint8Array([0xef, 0xbb, 0xbf, ...utf8]), windows1252]) {
    const imported = await importRecipients(new File([bytes], "recipients.csv"));
    assert.deepEqual(imported.columns, ["Name", "Email"]);
    assert.equal(imported.rows[0].Name, "Zoë");
  }
});

test("imports workbook data and rejects duplicate headers", async () => {
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet([["Name", "Email"], ["Jo", "jo@example.com"]]), "Recipients");
  const bytes = XLSX.write(workbook, { type: "array", bookType: "xlsx" });
  const imported = await importRecipients(new File([bytes], "recipients.xlsx"));
  assert.equal(imported.rows[0].Name, "Jo");

  const legacyBytes = XLSX.write(workbook, { type: "array", bookType: "biff8" });
  const legacy = await importRecipients(new File([legacyBytes], "recipients.xls"));
  assert.equal(legacy.rows[0].Email, "jo@example.com");

  const duplicateHeaders = new File(["Name,name\nA,B"], "bad.csv");
  await assert.rejects(importRecipients(duplicateHeaders), /unique/);
});

test("a failed recipient does not stop the rest of a batch", async () => {
  const results = await runBatch([1, 2, 3], 2, async (value) => {
    if (value === 2) throw new Error("PDF export failed");
    return value * 10;
  });
  assert.deepEqual(results.map((item) => item.result), [10, undefined, 30]);
  assert.equal(results[1].error?.message, "PDF export failed");
});

test("replaces placeholders across text runs without moving surrounding text", () => {
  const runs = ["Hello {{First", "Name}} and ", "{{Company}}!"];
  assert.deepEqual(replaceTextRuns(runs, { FirstName: "FirstName", Company: "Company" }, { FirstName: "John", Company: "Contoso" }), [
    "Hello John",
    " and ",
    "Contoso!",
  ]);
});

test("duplicate history is scoped to the template and retry selects only failed addresses", () => {
  const history = [
    { templateId: "deck-a", recipient: "John", email: "john@example.com", sendingStatus: "sent" as const, timestamp: "now" },
    { templateId: "deck-a", recipient: "Sarah", email: "sarah@example.com", generationStatus: "generated" as const, sendingStatus: "failed" as const, timestamp: "now" },
    { templateId: "deck-a", recipient: "Morgan", email: "morgan@example.com", generationStatus: "failed" as const, timestamp: "now" },
  ];
  assert.equal(findDeliveryRecord(history, "deck-a", "JOHN@example.com")?.sendingStatus, "sent");
  assert.equal(findDeliveryRecord(history, "deck-b", "john@example.com"), undefined);
  assert.deepEqual([...getRetryableEmails(history, "deck-a")], ["sarah@example.com", "morgan@example.com"]);
});

test("converts Office compressed-file byte arrays into actual binary slices", () => {
  const bytes = sliceDataToBytes([0x50, 0x4b, 0x03, 0x04, 0xff]);
  assert.deepEqual([...bytes], [0x50, 0x4b, 0x03, 0x04, 0xff]);
  assert.deepEqual([...sliceDataToBytes(new Uint8Array([1, 2, 3]))], [1, 2, 3]);
  assert.throws(() => sliceDataToBytes("504b0304"), /unsupported format/);
});

test("Outlook provider uses the default profile account and posts a PDF without credentials", async () => {
  const originalFetch = globalThis.fetch;
  const requests: Array<{ url: string; method: string; form?: FormData }> = [];
  globalThis.fetch = (async (input: RequestInfo | URL, init?: RequestInit) => {
    const url = String(input);
    const method = init?.method ?? "GET";
    if (url.endsWith("/api/outlook/accounts")) {
      return new Response(
        JSON.stringify({
          accounts: [{ email: "mail@example.com", displayName: "Mail User" }],
          defaultEmail: "mail@example.com",
        }),
        { status: 200, headers: { "Content-Type": "application/json" } }
      );
    }
    requests.push({ url, method, form: init?.body as FormData });
    return new Response("{\"status\":\"submitted\"}", { status: 202 });
  }) as typeof fetch;

  try {
    const service = new OutlookEmailService("https://localhost:49443");
    const accounts = await service.getAccounts();
    assert.equal(accounts[0].email, "mail@example.com");
    assert.equal(await service.getSenderAddress(), "mail@example.com");
    await service.sendEmail({
      recipient: "recipient@example.com",
      subject: "Invitation",
      htmlBody: "<p>Hello</p>",
      attachment: new Blob(["%PDF-test"], { type: "application/pdf" }),
      attachmentName: "Invitation.pdf",
    });

    assert.equal(requests.length, 1);
    assert.equal(requests[0].url, "https://localhost:49443/api/outlook/send");
    assert.equal(requests[0].method, "POST");
    assert.equal(requests[0].form?.get("recipient"), "recipient@example.com");
    assert.equal(requests[0].form?.get("account"), "mail@example.com");
    assert.equal(requests[0].form?.get("subject"), "Invitation");
    assert.equal((requests[0].form?.get("attachment") as File).name, "Invitation.pdf");
  } finally {
    globalThis.fetch = originalFetch;
  }
});

test("recipient column values override batch fallbacks, which override global defaults", () => {
  const mapped = { Workshop_name: "WorkshopName", Organizer: "Organizer" };
  const fallbacks = { Workshop_name: "Batch Workshop", Organizer: "Batch Organizer", Ambassador_title2: "Global Ambassador Title", Ambassador_mobile: "Global Mobile", Ambassador_email: "Global Email", Twitter_handle: "Global Twitter", Facebook_handle: "Global Facebook", Linkedin_handle: "Global Linkedin" };
  const resolved = applyFallbackValues(
    { WorkshopName: "Excel Workshop", Organizer: "", FirstName: "Ada" },
    mapped,
    fallbacks
  );
  assert.equal(renderTemplate("{{Workshop_name}} by {{Organizer}} at {{Ambassador_title2}}", resolved.recipient, resolved.mappings), "Excel Workshop by Batch Organizer at Global Ambassador Title");
  assert.equal(resolved.recipient.FirstName, "Ada");
  const shared = applyFallbackValues({ Name: "Ada" }, { Person: "Name" }, { Name: "Everyone" });
  assert.equal(renderTemplate("{{Person}} / {{Name}}", shared.recipient, shared.mappings), "Ada / Everyone");
  assert.deepEqual(
    validateRecipients([{ Email: "person@example.com" }], ["Workshop_name"], {}, "Email", { Workshop_name: "Batch Workshop" }),
    []
  );
});

test("a presentation keeps its identity when copied again but not when its slides change", async () => {
  const deck = async (slide: string, modified: string) => {
    const zip = new JSZip();
    zip.file("ppt/slides/slide1.xml", slide);
    zip.file("docProps/core.xml", modified);
    return new Blob([await zip.generateAsync({ type: "arraybuffer" })]);
  };
  const first = await identifyPresentation(await deck("Hello", "10:00"));
  assert.equal(await identifyPresentation(await deck("Hello", "11:00")), first);
  assert.notEqual(await identifyPresentation(await deck("Goodbye", "10:00")), first);
});

test("finds names and email columns under their usual spellings", () => {
  assert.equal(personName({ First_name: "Zoë", "Last Name": "Martin" }), "Zoë Martin");
  assert.equal(personName({ "Full name": "Sam Lee" }), "Sam Lee");
  assert.equal(personName({ Workshop_name: "Excel" }), "");
  assert.deepEqual(autoMapFields(["First_name"], ["Email", "First Name"]), { First_name: "First Name" });
  assert.equal(findEmailColumn(["Name", "E-mail"], []), "E-mail");
  assert.equal(findEmailColumn(["Name", "Contact"], [{ Name: "Sam", Contact: "sam@example.com" }]), "Contact");
  assert.equal(findEmailColumn(["Name"], [{ Name: "Sam" }]), "");
  assert.equal(describeFields(["A", "B", "C", "D", "E"]), "{{A}}, {{B}}, {{C}} and 2 more");
});

test("a cancelled batch starts nothing more, and the rest can be sent without repeats", async () => {
  const control = new BatchControl();
  const started: string[] = [];
  const people = ["a", "b", "c", "d"].map((name) => ({ email: `${name}@example.com` }));
  const outcomes = await runBatch(
    people,
    1,
    async (person) => {
      started.push(person.email);
      if (started.length === 2) control.cancel();
    },
    undefined,
    () => control.waitUntilResumed()
  );
  assert.deepEqual(started, ["a@example.com", "b@example.com"]);
  assert.equal(outcomes.length, 2);

  const history = started.map((email) => ({ templateId: "deck", recipient: email, email, sendingStatus: "sent" as const, timestamp: "" }));
  const left = selectUnsent(people, (person) => person.email, history, "deck");
  assert.deepEqual(left.map((person) => person.email), ["c@example.com", "d@example.com"]);
});

test("parallel workers never start past the end of a controlled batch", async () => {
  const seen: number[] = [];
  const outcomes = await runBatch([1, 2, 3], 2, async (value) => { seen.push(value); }, undefined, async () => true);
  assert.deepEqual(seen, [1, 2, 3]);
  assert.equal(outcomes.length, 3);
});

test("batch control pauses until resumed and cancels paused work", async () => {
  const control = new BatchControl();
  control.pause();
  let resumed = false;
  const waiting = control.waitUntilResumed();
  void waiting.then(() => { resumed = true; });
  await Promise.resolve();
  assert.equal(resumed, false);
  control.resume();
  assert.equal(await waiting, true);

  control.pause();
  const cancelled = control.waitUntilResumed();
  control.cancel();
  assert.equal(await cancelled, false);
  assert.equal(control.isCancelled, true);
});

test("the default email uses only the expected fields", async () => {
  const email = await readFile(resolve(process.cwd(), "src/email/default-email.html"), "utf8");
  assert.deepEqual([...scanPlaceholders(email).fields].sort(), ["First_name", "Sender_name", "Workshop_name"]);
});

test("embedded pictures are sent as inline attachments", () => {
  const { html, images } = extractInlineImages(`<img src='data:image/png;base64,QQ=='><img alt="x" src="data:image/png;base64,QQ=="><img src="data:image/jpeg;base64,Qg=="><img src="https://example.com/a.png">`);
  assert.deepEqual(images.map(({ contentType, contentBytes }) => [contentType, contentBytes]), [["image/png", "QQ=="], ["image/jpeg", "Qg=="]]);
  assert.equal(html, `<img src="cid:image1@mailmerge"><img alt="x" src="cid:image1@mailmerge"><img src="cid:image2@mailmerge"><img src="https://example.com/a.png">`);
});
