/* global Blob, document, fetch, FormData, HTMLElement, localStorage, window */
// The desktop add-in shows the same pane as the web add-in. This stands in for the few parts of
// Office.js the pane uses, and must run before taskpane.ts.

import { startUpdates } from "./updates";

const CONFIG_KEY = "powerpoint-mail-merge-config-v1";
const HIDDEN = ["#pdf-service-settings", "#provider-settings"];

type Callback = (result: { status: string; value?: unknown; error?: Error }) => void;

function getFileAsync(_type: string, _options: unknown, complete: Callback): void {
  void (async () => {
    try {
      const response = await fetch("/api/presentation");
      if (!response.ok) throw new Error(await response.text());
      const data = await response.arrayBuffer();
      complete({
        status: "succeeded",
        value: {
          size: data.byteLength,
          sliceCount: 1,
          getSliceAsync: (_index: number, done: Callback) =>
            done({ status: "succeeded", value: { data, size: data.byteLength } }),
          closeAsync: (done: Callback) => done({ status: "succeeded" }),
        },
      });
    } catch (error) {
      complete({ status: "failed", error: error as Error });
    }
  })();
}

function preparePane(): void {
  localStorage.setItem(
    CONFIG_KEY,
    JSON.stringify({ provider: "outlook", pdf: window.location.origin })
  );
  document.querySelectorAll<HTMLElement>(HIDDEN.join(",")).forEach((item) => {
    item.style.display = "none";
  });
  // Microsoft 365 Graph needs its own sign-in and is not available in the desktop add-in.
  document.querySelector('#email-provider option[value="graph"]')?.remove();
}

async function mailMergeSave(file: Blob, name: string): Promise<void> {
  const body = new FormData();
  body.append("file", file, "file.pdf");
  const response = await fetch(`/api/save/${encodeURIComponent(name)}`, { method: "POST", body });
  if (!response.ok) throw new Error(`The PDF could not be saved. ${await response.text()}`);
}

Object.assign(window, { mailMergeSave });

(window as unknown as { Office: unknown }).Office = {
  HostType: { PowerPoint: "PowerPoint" },
  FileType: { Compressed: "compressed" },
  AsyncResultStatus: { Succeeded: "succeeded", Failed: "failed" },
  context: { host: "PowerPoint", document: { getFileAsync } },
  onReady: (ready: (info: { host: string }) => void) => {
    preparePane();
    ready({ host: "PowerPoint" });
    void startUpdates();
  },
};
