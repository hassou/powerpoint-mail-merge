/* global Blob, Response, btoa, fetch, window */
import {
  BrowserCacheLocation,
  PublicClientApplication,
  type AccountInfo,
  type AuthenticationResult,
} from "@azure/msal-browser";
import { runBatch, type BatchOutcome } from "./batchRunner";
import { extractInlineImages, type InlineImage } from "./inlineImages";

export interface EmailMessage {
  recipient: string;
  subject: string;
  htmlBody: string;
  attachment: Blob;
  attachmentName: string;
}

export interface IEmailService {
  getSenderAddress(): Promise<string>;
  sendEmail(message: EmailMessage): Promise<void>;
  sendBatch(
    messages: EmailMessage[],
    concurrency?: number
  ): Promise<BatchOutcome<EmailMessage, void>[]>;
}

const GRAPH_SCOPES = ["User.Read", "Mail.Send"];
const GRAPH_ROOT = "https://graph.microsoft.com/v1.0";
const MAX_INLINE_ATTACHMENT_BYTES = 2.5 * 1024 * 1024;

export class GraphEmailService implements IEmailService {
  private readonly client: PublicClientApplication;
  private initialized?: Promise<void>;
  private account?: AccountInfo;

  constructor(clientId: string, tenantId: string) {
    if (!clientId.trim() || !tenantId.trim()) {
      throw new Error("Enter the Microsoft Entra application and tenant IDs in Email settings.");
    }
    this.client = new PublicClientApplication({
      auth: {
        clientId: clientId.trim(),
        authority: `https://login.microsoftonline.com/${tenantId.trim()}`,
        redirectUri: window.location.origin,
      },
      cache: { cacheLocation: BrowserCacheLocation.MemoryStorage },
    });
  }

  async getSenderAddress(): Promise<string> {
    const token = await this.acquireToken();
    const response = await fetch(`${GRAPH_ROOT}/me?$select=mail,userPrincipalName`, {
      headers: { Authorization: `Bearer ${token}` },
    });
    if (!response.ok) throw new Error("Microsoft Graph could not read the signed-in account.");
    const profile = (await response.json()) as { mail?: string; userPrincipalName?: string };
    return profile.mail || profile.userPrincipalName || "";
  }

  async sendEmail(message: EmailMessage): Promise<void> {
    const token = await this.acquireToken();
    if (message.attachment.size > MAX_INLINE_ATTACHMENT_BYTES) {
      await this.sendLargeAttachment(token, message);
      return;
    }
    const contentBytes = await blobToBase64(message.attachment);
    const { html, images } = extractInlineImages(message.htmlBody);
    const response = await fetch(`${GRAPH_ROOT}/me/sendMail`, {
      method: "POST",
      headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
      body: JSON.stringify({
        message: {
          subject: message.subject,
          body: { contentType: "HTML", content: html },
          toRecipients: [{ emailAddress: { address: message.recipient } }],
          attachments: [
            {
              "@odata.type": "#microsoft.graph.fileAttachment",
              name: message.attachmentName,
              contentType: "application/pdf",
              contentBytes,
            },
            ...images.map(graphInlineImage),
          ],
        },
        saveToSentItems: true,
      }),
    });
    if (!response.ok) {
      const graphError = (await response.json().catch(() => ({}))) as {
        error?: { message?: string };
      };
      throw new Error(
        graphError.error?.message || `Microsoft Graph returned status ${response.status}.`
      );
    }
  }

  async sendBatch(
    messages: EmailMessage[],
    concurrency = 2
  ): Promise<BatchOutcome<EmailMessage, void>[]> {
    return runBatch(messages, concurrency, (message) => this.sendEmail(message));
  }

  private async sendLargeAttachment(token: string, message: EmailMessage): Promise<void> {
    const { html, images } = extractInlineImages(message.htmlBody);
    const draftResponse = await fetch(`${GRAPH_ROOT}/me/messages`, {
      method: "POST",
      headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
      body: JSON.stringify({
        subject: message.subject,
        body: { contentType: "HTML", content: html },
        toRecipients: [{ emailAddress: { address: message.recipient } }],
        attachments: images.map(graphInlineImage),
      }),
    });
    if (!draftResponse.ok)
      throw await graphFailure(draftResponse, "Microsoft Graph could not create an email draft.");
    const draft = (await draftResponse.json()) as { id: string };
    const sessionResponse = await fetch(
      `${GRAPH_ROOT}/me/messages/${encodeURIComponent(draft.id)}/attachments/createUploadSession`,
      {
        method: "POST",
        headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
        body: JSON.stringify({
          attachmentItem: {
            attachmentType: "file",
            name: message.attachmentName,
            contentType: "application/pdf",
            size: message.attachment.size,
          },
        }),
      }
    );
    if (!sessionResponse.ok)
      throw await graphFailure(
        sessionResponse,
        "Microsoft Graph could not prepare the PDF attachment."
      );
    const session = (await sessionResponse.json()) as { uploadUrl: string };
    const chunkSize = 320 * 1024 * 10;
    for (let start = 0; start < message.attachment.size; start += chunkSize) {
      const end = Math.min(start + chunkSize, message.attachment.size) - 1;
      const chunk = message.attachment.slice(start, end + 1);
      const uploadResponse = await fetch(session.uploadUrl, {
        method: "PUT",
        headers: { "Content-Range": `bytes ${start}-${end}/${message.attachment.size}` },
        body: chunk,
      });
      if (!uploadResponse.ok && uploadResponse.status !== 202) {
        throw await graphFailure(
          uploadResponse,
          "Microsoft Graph could not upload the PDF attachment."
        );
      }
    }
    const sendResponse = await fetch(
      `${GRAPH_ROOT}/me/messages/${encodeURIComponent(draft.id)}/send`,
      {
        method: "POST",
        headers: { Authorization: `Bearer ${token}` },
      }
    );
    if (!sendResponse.ok)
      throw await graphFailure(sendResponse, "Microsoft Graph could not send the prepared email.");
  }

  private async acquireToken(): Promise<string> {
    this.initialized ??= this.client.initialize();
    await this.initialized;
    this.account ??= this.client.getAllAccounts()[0];
    let result: AuthenticationResult;
    try {
      result = await this.client.acquireTokenSilent({
        scopes: GRAPH_SCOPES,
        account: this.account,
      });
    } catch {
      result = await this.client.acquireTokenPopup({ scopes: GRAPH_SCOPES, account: this.account });
    }
    this.account = result.account ?? this.account;
    return result.accessToken;
  }
}

function graphInlineImage(image: InlineImage) {
  return {
    "@odata.type": "#microsoft.graph.fileAttachment",
    name: image.contentId.split("@")[0],
    contentType: image.contentType,
    contentBytes: image.contentBytes,
    contentId: image.contentId,
    isInline: true,
  };
}

async function blobToBase64(blob: Blob): Promise<string> {
  const bytes = new Uint8Array(await blob.arrayBuffer());
  let binary = "";
  const chunkSize = 0x8000;
  for (let offset = 0; offset < bytes.length; offset += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(offset, offset + chunkSize));
  }
  return btoa(binary);
}

async function graphFailure(response: Response, fallback: string): Promise<Error> {
  const error = (await response.json().catch(() => ({}))) as { error?: { message?: string } };
  return new Error(error.error?.message || `${fallback} (status ${response.status}).`);
}
