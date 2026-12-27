/* global FormData, Response, fetch */
import { runBatch, type BatchOutcome } from "./batchRunner";
import type { EmailMessage, IEmailService } from "./emailService";

export interface OutlookAccount {
  email: string;
  displayName: string;
}

interface OutlookAccountsResponse {
  accounts: OutlookAccount[];
  defaultEmail: string;
}

export class OutlookEmailService implements IEmailService {
  private selectedAccount = "";

  constructor(private readonly serviceUrl: string) {}

  async getAccounts(): Promise<OutlookAccount[]> {
    const response = await fetch(`${this.baseUrl()}/api/outlook/accounts`);
    if (!response.ok)
      throw await responseFailure(response, "Could not read accounts from classic Outlook.");
    const result = (await response.json()) as OutlookAccountsResponse;
    if (!result.accounts.length)
      throw new Error("No signed-in accounts were found in the classic Outlook profile.");
    this.selectedAccount = result.defaultEmail || result.accounts[0].email;
    return result.accounts;
  }

  getSenderAddress(): Promise<string> {
    return Promise.resolve(this.selectedAccount);
  }

  selectAccount(email: string): void {
    this.selectedAccount = email.trim();
  }

  async sendEmail(message: EmailMessage): Promise<void> {
    if (!this.selectedAccount)
      throw new Error("Connect classic Outlook and choose a sending account first.");
    const form = new FormData();
    form.append("recipient", message.recipient);
    form.append("account", this.selectedAccount);
    form.append("subject", message.subject);
    form.append("htmlBody", message.htmlBody);
    form.append("attachment", message.attachment, message.attachmentName);
    const response = await fetch(`${this.baseUrl()}/api/outlook/send`, {
      method: "POST",
      body: form,
    });
    if (!response.ok)
      throw await responseFailure(response, "Classic Outlook could not send this email.");
  }

  sendBatch(
    messages: EmailMessage[],
    concurrency = 1
  ): Promise<BatchOutcome<EmailMessage, void>[]> {
    return runBatch(messages, concurrency, (message) => this.sendEmail(message));
  }

  private baseUrl(): string {
    const url = this.serviceUrl.trim().replace(/\/$/, "");
    if (!url.startsWith("https://"))
      throw new Error("The Outlook companion service URL must use HTTPS.");
    return url;
  }
}

async function responseFailure(response: Response, fallback: string): Promise<Error> {
  const detail = await response.text();
  return new Error(detail || `${fallback} (status ${response.status}).`);
}
