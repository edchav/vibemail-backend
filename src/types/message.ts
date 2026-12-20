/**
 * The engine's own message shapes, exactly as CONTRACT.md 6.3 defines them. The API returns
 * them, the store keeps them, and a provider (./provider) produces them.
 */

export type Recipient = { name: string | null; address: string | null };

export type MessageSummary = {
  id: string;
  conversationId: string | null;
  internetMessageId: string | null;
  parentFolderId: string;
  subject: string | null;
  bodyPreview: string;
  from: Recipient | null;
  sender: Recipient | null;
  toRecipients: Recipient[];
  ccRecipients: Recipient[];
  bccRecipients: Recipient[];
  replyTo: Recipient[];
  receivedDateTime: string; // ISO 8601 UTC
  sentDateTime: string | null;
  lastModifiedDateTime: string;
  isRead: boolean;
  hasAttachments: boolean;
  importance: 'low' | 'normal' | 'high';
  inferenceClassification: 'focused' | 'other' | null;
  flagStatus: 'notFlagged' | 'complete' | 'flagged';
  categories: string[];
  webLink: string | null;
  fetchedAt: string; // when the engine sent the request that produced this copy (5.12)
};

export type Message = MessageSummary & {
  body: { contentType: 'html' | 'text'; content: string };
};
