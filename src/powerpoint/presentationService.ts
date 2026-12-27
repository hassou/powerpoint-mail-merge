/* global Blob, crypto, DOMParser, Element, Office, TextEncoder, XMLDocument, XMLSerializer */
import JSZip from "jszip";
import { scanPlaceholders } from "../merge/engine";
import type { FieldMapping, PlaceholderScan, Recipient } from "../merge/models";

const DRAWING_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";
const SLIDE_PATH = /^ppt\/slides\/slide(\d+)\.xml$/;

// What the slides are made of. Other parts, such as docProps, change every time PowerPoint copies the file.
const CONTENT_PATH =
  /^ppt\/(presentation\.xml$|(slides|slideLayouts|slideMasters|theme|media|charts|diagrams|embeddings)\/)/;

export interface PresentationScan extends PlaceholderScan {
  occurrences: Record<string, number>;
  slides: string[][];
  slideTexts: string[];
  slideCount: number;
}

export function sliceDataToBytes(data: unknown): Uint8Array {
  if (Array.isArray(data)) {
    if (
      data.some(
        (value) => typeof value !== "number" || !Number.isInteger(value) || value < 0 || value > 255
      )
    ) {
      throw new Error("PowerPoint returned an invalid compressed file slice.");
    }
    return Uint8Array.from(data);
  }
  if (data instanceof ArrayBuffer) return new Uint8Array(data);
  if (ArrayBuffer.isView(data)) {
    return new Uint8Array(data.buffer, data.byteOffset, data.byteLength);
  }
  throw new Error("PowerPoint returned compressed presentation data in an unsupported format.");
}

function officeCall<T>(
  invoke: (complete: (result: Office.AsyncResult<T>) => void) => void
): Promise<T> {
  return new Promise((resolve, reject) => {
    invoke((result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) resolve(result.value);
      else
        reject(
          new Error(result.error?.message || "PowerPoint could not read the open presentation.")
        );
    });
  });
}

export async function readOpenPresentation(): Promise<Blob> {
  if (Office.context.host !== Office.HostType.PowerPoint) {
    throw new Error("Open this add-in in PowerPoint to read the active presentation.");
  }
  const handle = await officeCall<Office.File>((complete) =>
    Office.context.document.getFileAsync(
      Office.FileType.Compressed,
      { sliceSize: 1024 * 1024 },
      complete
    )
  );
  try {
    const slices: Uint8Array[] = [];
    for (let index = 0; index < handle.sliceCount; index += 1) {
      const slice = await officeCall<Office.Slice>((complete) =>
        handle.getSliceAsync(index, complete)
      );
      const bytes = sliceDataToBytes(slice.data);
      if (bytes.byteLength !== slice.size) {
        throw new Error(
          "PowerPoint returned an incomplete presentation slice. Close and reopen the presentation, then try again."
        );
      }
      slices.push(bytes);
    }
    const presentation = new Blob(slices, {
      type: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    });
    if (presentation.size !== handle.size) {
      throw new Error(
        "PowerPoint returned an incomplete presentation file. Close and reopen the presentation, then try again."
      );
    }
    return presentation;
  } finally {
    await officeCall<void>((complete) => handle.closeAsync(complete));
  }
}

function parseSlide(xml: string): XMLDocument {
  const document = new DOMParser().parseFromString(xml, "application/xml");
  if (document.getElementsByTagName("parsererror").length) {
    throw new Error("A slide in this presentation contains invalid XML.");
  }
  return document;
}

function textNodesInParagraph(paragraph: Element): Element[] {
  return Array.from(paragraph.getElementsByTagNameNS(DRAWING_NS, "t"));
}

export function replaceTextRuns(
  textRuns: string[],
  mappings: FieldMapping,
  recipient: Recipient
): string[] {
  const original = [...textRuns];
  const wholeText = original.join("");
  const pattern = /\{\{\s*([A-Za-z][A-Za-z0-9_. -]*)\s*\}\}/g;
  const matches = [...wholeText.matchAll(pattern)];
  for (const match of matches.reverse()) {
    const start = match.index ?? 0;
    const end = start + match[0].length;
    const column = mappings[match[1].trim()];
    const replacement = column ? recipient[column] : undefined;
    if (replacement === undefined) continue;
    let offset = 0;
    let startNode = -1;
    let endNode = -1;
    let startOffset = 0;
    let endOffset = 0;
    for (let index = 0; index < original.length; index += 1) {
      const next = offset + original[index].length;
      if (startNode < 0 && start >= offset && start < next) {
        startNode = index;
        startOffset = start - offset;
      }
      if (endNode < 0 && end > offset && end <= next) {
        endNode = index;
        endOffset = end - offset;
      }
      offset = next;
    }
    if (startNode < 0 || endNode < 0) continue;

    if (startNode === endNode) {
      original[startNode] =
        `${original[startNode].slice(0, startOffset)}${replacement}${original[startNode].slice(endOffset)}`;
    } else {
      original[startNode] = `${original[startNode].slice(0, startOffset)}${replacement}`;
      for (let index = startNode + 1; index < endNode; index += 1) original[index] = "";
      original[endNode] = original[endNode].slice(endOffset);
    }
  }
  return original;
}

function replaceParagraph(nodes: Element[], mappings: FieldMapping, recipient: Recipient): void {
  const textRuns = replaceTextRuns(
    nodes.map((node) => node.textContent ?? ""),
    mappings,
    recipient
  );
  nodes.forEach((node, index) => {
    node.textContent = textRuns[index];
  });
}

async function sha256(data: Uint8Array): Promise<string> {
  const digest = await crypto.subtle.digest("SHA-256", data);
  return Array.from(new Uint8Array(digest), (byte) => byte.toString(16).padStart(2, "0")).join("");
}

/** Stays the same until the slides change, so the sent history survives scanning them again. */
export async function identifyPresentation(presentation: Blob): Promise<string> {
  const zip = await JSZip.loadAsync(await presentation.arrayBuffer());
  const names = Object.keys(zip.files)
    .filter((name) => CONTENT_PATH.test(name) && !zip.files[name].dir)
    .sort();
  const parts: string[] = [];
  for (const name of names)
    parts.push(`${name}:${await sha256(await zip.files[name].async("uint8array"))}`);
  return sha256(new TextEncoder().encode(parts.join("\n")));
}

export async function scanPresentation(presentation: Blob): Promise<PresentationScan> {
  const zip = await JSZip.loadAsync(presentation);
  const entries = Object.values(zip.files)
    .map((file) => ({ file, match: file.name.match(SLIDE_PATH) }))
    .filter((entry): entry is { file: JSZip.JSZipObject; match: RegExpMatchArray } => !!entry.match)
    .sort((left, right) => Number(left.match[1]) - Number(right.match[1]));
  const fields = new Set<string>();
  const malformed = new Set<string>();
  const occurrences: Record<string, number> = {};
  const slides: string[][] = [];
  const slideTexts: string[] = [];

  for (const { file } of entries) {
    const document = parseSlide(await file.async("text"));
    const slideFields: string[] = [];
    const slideParagraphs: string[] = [];
    for (const paragraph of Array.from(document.getElementsByTagNameNS(DRAWING_NS, "p"))) {
      const text = textNodesInParagraph(paragraph)
        .map((node) => node.textContent ?? "")
        .join("");
      if (text) slideParagraphs.push(text);
      const scan = scanPlaceholders(text);
      scan.fields.forEach((field) => {
        fields.add(field);
        slideFields.push(field);
      });
      for (const match of text.matchAll(/\{\{\s*([A-Za-z][A-Za-z0-9_. -]*)\s*\}\}/g)) {
        const field = match[1].trim();
        occurrences[field] = (occurrences[field] ?? 0) + 1;
      }
      scan.malformed.forEach((token) => malformed.add(token));
    }
    slides.push(slideFields);
    slideTexts.push(slideParagraphs.join("\n"));
  }
  if (!entries.length) throw new Error("No slide content was found in the active presentation.");
  return {
    fields: [...fields],
    malformed: [...malformed],
    occurrences,
    slides,
    slideTexts,
    slideCount: entries.length,
  };
}

export async function personalizePresentation(
  template: Blob,
  mappings: FieldMapping,
  recipient: Recipient
): Promise<Blob> {
  const zip = await JSZip.loadAsync(template);
  const entries = Object.values(zip.files).filter((file) => SLIDE_PATH.test(file.name));
  for (const file of entries) {
    const document = parseSlide(await file.async("text"));
    for (const paragraph of Array.from(document.getElementsByTagNameNS(DRAWING_NS, "p"))) {
      replaceParagraph(textNodesInParagraph(paragraph), mappings, recipient);
    }
    zip.file(file.name, new XMLSerializer().serializeToString(document));
  }
  return zip.generateAsync({
    type: "blob",
    mimeType: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
  });
}
