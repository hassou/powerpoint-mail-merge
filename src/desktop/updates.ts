/* global document, fetch, HTMLButtonElement, HTMLElement, window */
// Tells the user about new versions. Only the desktop add-in has these requests.

interface UpdateStatus {
  state: "none" | "available" | "restart";
  current: string;
  version: string;
}

function button(text: string, style: string, onClick: () => void): HTMLButtonElement {
  const item = document.createElement("button");
  item.type = "button";
  item.className = `button ${style}`;
  item.textContent = text;
  item.addEventListener("click", onClick);
  return item;
}

function showBanner(message: string, ...actions: HTMLElement[]): void {
  document.getElementById("update-banner")?.remove();
  const banner = document.createElement("div");
  banner.id = "update-banner";
  banner.className = "update-banner";
  banner.setAttribute("role", "status");
  const text = document.createElement("span");
  text.textContent = message;
  const row = document.createElement("div");
  row.className = "update-actions";
  row.append(...actions);
  banner.append(text, row);
  document.querySelector(".masthead")?.after(banner);
}

const notes = () => button("What's new", "secondary", () => void post("notes"));

async function post(action: "install" | "notes"): Promise<void> {
  const response = await fetch(`/api/update/${action}`, { method: "POST" });
  if (!response.ok) throw new Error(await response.text());
}

async function install(version: string): Promise<void> {
  showBanner(`Installing version ${version}… You can keep working.`);
  try {
    await post("install");
    showRestart(version);
  } catch (error) {
    showBanner(
      error instanceof Error ? error.message : "The update could not be installed.",
      button("Try again", "secondary", () => void install(version)),
      button("Download page", "secondary", () => void post("notes"))
    );
  }
}

function showRestart(version: string): void {
  showBanner(`Version ${version} is installed. Close and reopen PowerPoint to use it.`);
}

async function check(): Promise<UpdateStatus> {
  const response = await fetch("/api/update");
  if (!response.ok) throw new Error(await response.text());
  const status = (await response.json()) as UpdateStatus;
  if (status.state === "restart") showRestart(status.version);
  if (status.state === "available")
    showBanner(
      `Version ${status.version} is available.`,
      button("Update", "primary", () => void install(status.version)),
      notes()
    );
  return status;
}

function addVersionToSettings(version: string): void {
  const line = document.createElement("div");
  line.className = "version-line";
  const text = document.createElement("span");
  text.textContent = `Mail Merge ${version}`;
  const link = button("Check for updates", "secondary", () => {
    link.disabled = true;
    text.textContent = "Checking…";
    check()
      .then((status) => {
        text.textContent =
          status.state === "none"
            ? `Mail Merge ${version} is up to date.`
            : `Version ${status.version} is ready. Close this window to see it.`;
      })
      .catch(() => (text.textContent = "Could not check. Is this PC online?"))
      .finally(() => (link.disabled = false));
  });
  line.append(text, link);
  document.querySelector("#settings-form .dialog-actions")?.before(line);
}

export async function startUpdates(): Promise<void> {
  const response = await fetch("/api/version");
  if (response.ok) addVersionToSettings(await response.text());
  // Working offline is fine, so a failed automatic check stays quiet.
  await check().catch(() => undefined);
}
