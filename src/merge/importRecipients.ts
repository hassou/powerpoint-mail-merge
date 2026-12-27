/* global ArrayBuffer, File, TextDecoder */
import type { ImportedRecipients, Recipient } from "./models";

const MAX_IMPORT_BYTES = 15 * 1024 * 1024;

// XLSX reads a CSV without a byte order mark as Windows-1252, which garbles accented names in UTF-8 files.
function decodeUtf8(data: ArrayBuffer): string | undefined {
  try {
    return new TextDecoder("utf-8", { fatal: true }).decode(data);
  } catch {
    return undefined;
  }
}

export async function importRecipients(file: File): Promise<ImportedRecipients> {
  const extension = file.name.split(".").pop()?.toLocaleLowerCase();
  if (!extension || !["xlsx", "xls", "csv"].includes(extension)) {
    throw new Error("Choose an Excel workbook (.xlsx or .xls) or a CSV file.");
  }
  if (file.size === 0 || file.size > MAX_IMPORT_BYTES) {
    throw new Error("The selected file is empty or larger than the 15 MB import limit.");
  }

  const XLSX = await import("xlsx");
  const data = await file.arrayBuffer();
  const text = extension === "csv" ? decodeUtf8(data) : undefined;
  const workbook = XLSX.read(text ?? data, {
    type: text === undefined ? "array" : "string",
    raw: false,
    cellDates: false,
  });
  const sheetName = workbook.SheetNames[0];
  if (!sheetName) throw new Error("The selected file does not contain a worksheet.");

  const matrix = XLSX.utils.sheet_to_json<unknown[]>(workbook.Sheets[sheetName], {
    header: 1,
    defval: "",
    raw: false,
    blankrows: false,
  });
  const headerRow = matrix.shift()?.map((value) => String(value ?? "").trim()) ?? [];
  if (headerRow.length === 0 || headerRow.some((header) => !header)) {
    throw new Error("The first row must contain a name for every column.");
  }
  if (new Set(headerRow.map((header) => header.toLocaleLowerCase())).size !== headerRow.length) {
    throw new Error("Column names must be unique, ignoring capitalization.");
  }
  const rows: Recipient[] = matrix
    .filter((row) => row.some((value) => String(value ?? "").trim() !== ""))
    .map((row) =>
      Object.fromEntries(
        headerRow.map((header, index) => [header, String(row[index] ?? "").trim()])
      )
    );
  if (!rows.length) throw new Error("The selected file has headers but no recipient rows.");

  return { columns: headerRow, rows };
}
