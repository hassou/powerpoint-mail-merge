export type Recipient = Record<string, string>;

export interface ImportedRecipients {
  columns: string[];
  rows: Recipient[];
}

export interface PlaceholderScan {
  fields: string[];
  malformed: string[];
}

export type FieldMapping = Record<string, string>;

export interface RecipientIssue {
  row: number;
  message: string;
}
