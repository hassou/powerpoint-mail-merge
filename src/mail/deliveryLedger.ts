export interface DeliveryRecord {
  templateId: string;
  recipient: string;
  email: string;
  generationStatus?: "generated" | "failed";
  sendingStatus?: "sent" | "failed";
  timestamp: string;
  error?: string;
}

export function findDeliveryRecord<T extends DeliveryRecord>(
  records: T[],
  templateId: string,
  email: string
): T | undefined {
  const normalizedEmail = email.trim().toLocaleLowerCase();
  return records.find(
    (record) =>
      record.templateId === templateId &&
      record.email.trim().toLocaleLowerCase() === normalizedEmail
  );
}

/** Everyone without a successful send, including people a cancelled batch never reached. */
export function selectUnsent<R>(
  recipients: R[],
  emailOf: (recipient: R) => string,
  records: DeliveryRecord[],
  templateId: string
): R[] {
  return recipients.filter(
    (recipient) =>
      findDeliveryRecord(records, templateId, emailOf(recipient))?.sendingStatus !== "sent"
  );
}

export function getRetryableEmails(records: DeliveryRecord[], templateId: string): Set<string> {
  return new Set(
    records
      .filter(
        (record) =>
          record.templateId === templateId &&
          record.sendingStatus !== "sent" &&
          (record.sendingStatus === "failed" || record.generationStatus === "failed")
      )
      .map((record) => record.email.trim().toLocaleLowerCase())
  );
}
