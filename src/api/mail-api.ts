/**
 * Mail API operations via Microsoft Graph.
 */

import * as fs from 'fs';
import * as path from 'path';
import { graphRequest, expectGraphList } from './graph-client.js';
import { type Result, ok, err } from '../types/result.js';
import { ErrorCode, createError, type McpError } from '../types/errors.js';

export interface MailRecipient {
  name?: string;
  address: string;
}

export interface MailSummary {
  entry_id: string;
  subject: string;
  sender_name: string;
  sender_address: string;
  to: string[];
  cc: string[];
  received_time: string;
  has_attachments: boolean;
  is_read: boolean;
  importance: string;
  conversation_id: string;
}

export interface MailDetail extends MailSummary {
  body: string;
  body_html?: string;
  bcc: string[];
  attachments: Array<{
    id: string;
    name: string;
    size: number;
    content_type: string;
    is_inline: boolean;
    data_base64?: string;
  }>;
}

function parseRecipient(r: any): string {
  if (!r) return '';
  const email = r.EmailAddress || r.emailAddress;
  return email?.Address || email?.address || email?.Name || email?.name || '';
}

function mapGraphMessage(msg: any): MailSummary {
  const from = msg.From || msg.from || msg.Sender || msg.sender;
  return {
    entry_id: msg.Id || msg.id,
    subject: msg.Subject || msg.subject || '',
    sender_name: from?.EmailAddress?.Name || from?.emailAddress?.name || '',
    sender_address: from?.EmailAddress?.Address || from?.emailAddress?.address || '',
    to: (msg.ToRecipients || msg.toRecipients || []).map(parseRecipient).filter(Boolean),
    cc: (msg.CcRecipients || msg.ccRecipients || []).map(parseRecipient).filter(Boolean),
    received_time: msg.ReceivedDateTime || msg.receivedDateTime || '',
    has_attachments: Boolean(msg.HasAttachments ?? msg.hasAttachments),
    is_read: Boolean(msg.IsRead ?? msg.isRead),
    importance: (msg.Importance || msg.importance || 'normal').toLowerCase(),
    conversation_id: msg.ConversationId || msg.conversationId || '',
  };
}

export async function whoami(): Promise<Result<{
  display_name: string;
  email: string;
  inbox_unread: number;
  inbox_total: number;
}>> {
  const userRes = await graphRequest<any>('/me');
  if (!userRes.ok) return userRes;

  const inboxRes = await graphRequest<any>('/me/mailFolders/inbox');
  const unread = inboxRes.ok ? (inboxRes.value.UnreadItemCount ?? inboxRes.value.unreadItemCount ?? 0) : 0;
  const total = inboxRes.ok ? (inboxRes.value.TotalItemCount ?? inboxRes.value.totalItemCount ?? 0) : 0;

  return ok({
    display_name: userRes.value.DisplayName || userRes.value.displayName || '',
    email: userRes.value.EmailAddress || userRes.value.mail || userRes.value.userPrincipalName || '',
    inbox_unread: unread,
    inbox_total: total,
  });
}

export async function listFolders(maxDepth = 3): Promise<Result<any[]>> {
  const res = await graphRequest<any>('/me/mailFolders?$top=100&$select=id,displayName,parentFolderId,unreadItemCount,totalItemCount');
  if (!res.ok) return res;

  const listRes = expectGraphList(res.value, 'GET /me/mailFolders');
  if (!listRes.ok) return listRes;

  const folders = listRes.value.map((f: any) => ({
    id: f.id,
    name: f.displayName,
    unread_count: f.unreadItemCount,
    total_count: f.totalItemCount,
    parent_id: f.parentFolderId,
  }));

  return ok(folders);
}

export async function listMail(options: {
  folder?: string;
  limit?: number;
  unreadOnly?: boolean;
  sinceIso?: string;
  sort?: 'newest' | 'oldest';
  cursor?: string;
}): Promise<Result<{ items: MailSummary[]; next_cursor?: string }>> {
  const limit = Math.min(options.limit ?? 20, 100);
  const folder = options.folder && options.folder.toLowerCase() !== 'inbox' ? options.folder : 'inbox';
  
  const params = new URLSearchParams();
  params.set('$top', String(limit));
  params.set('$select', 'id,subject,from,sender,toRecipients,ccRecipients,hasAttachments,isRead,receivedDateTime,importance,conversationId');
  params.set('$orderby', options.sort === 'oldest' ? 'receivedDateTime asc' : 'receivedDateTime desc');

  const filters: string[] = [];
  if (options.unreadOnly) filters.push('isRead eq false');
  if (options.sinceIso) filters.push(`receivedDateTime ge ${options.sinceIso}`);
  if (filters.length > 0) params.set('$filter', filters.join(' and '));

  if (options.cursor) {
    params.set('$skip', options.cursor);
  }

  const endpoint = `/me/mailFolders/${encodeURIComponent(folder)}/messages?${params.toString()}`;
  const res = await graphRequest<any>(endpoint);
  if (!res.ok) return res;

  const rawItems = res.value.value || [];
  const items = rawItems.map(mapGraphMessage);

  const nextSkip = options.cursor ? parseInt(options.cursor, 10) + items.length : items.length;
  const next_cursor = rawItems.length >= limit ? String(nextSkip) : undefined;

  return ok({ items, next_cursor });
}

export async function readMail(options: {
  entryId: string;
  includeHtml?: boolean;
  maxBodyBytes?: number;
  attachments?: 'none' | 'metadata' | 'base64';
}): Promise<Result<MailDetail>> {
  const endpoint = `/me/messages/${encodeURIComponent(options.entryId)}?$expand=attachments`;
  const res = await graphRequest<any>(endpoint);
  if (!res.ok) return res;

  const msg = res.value;
  const summary = mapGraphMessage(msg);

  const bodyObj = msg.Body || msg.body;
  let body = bodyObj?.Content || bodyObj?.content || '';
  const contentType = (bodyObj?.ContentType || bodyObj?.contentType || '').toLowerCase();
  if (contentType === 'html' && !options.includeHtml) {
    body = body.replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim();
  }

  if (options.maxBodyBytes && body.length > options.maxBodyBytes) {
    body = body.substring(0, options.maxBodyBytes);
  }

  const attachmentsMode = options.attachments ?? 'metadata';
  const rawAttachments = msg.Attachments || msg.attachments || [];
  const attachments = rawAttachments.map((att: any) => {
    const item: any = {
      id: att.Id || att.id,
      name: att.Name || att.name,
      size: att.Size || att.size,
      content_type: att.ContentType || att.contentType,
      is_inline: Boolean(att.IsInline ?? att.isInline),
    };
    const contentBytes = att.ContentBytes || att.contentBytes;
    if (attachmentsMode === 'base64' && contentBytes) {
      item.data_base64 = contentBytes;
    }
    return item;
  });

  return ok({
    ...summary,
    body,
    body_html: options.includeHtml && contentType === 'html' ? (bodyObj?.Content || bodyObj?.content) : undefined,
    bcc: (msg.BccRecipients || msg.bccRecipients || []).map(parseRecipient).filter(Boolean),
    attachments,
  });
}

export async function searchMail(options: {
  query: string;
  folder?: string;
  limit?: number;
  cursor?: string;
}): Promise<Result<{ items: MailSummary[]; next_cursor?: string }>> {
  const limit = Math.min(options.limit ?? 20, 100);
  const params = new URLSearchParams();
  params.set('$top', String(limit));
  params.set('$search', `"${options.query}"`);
  params.set('$select', 'id,subject,from,sender,toRecipients,ccRecipients,hasAttachments,isRead,receivedDateTime,importance,conversationId');

  const endpoint = `/me/messages?${params.toString()}`;
  const res = await graphRequest<any>(endpoint);
  if (!res.ok) return res;

  const rawItems = res.value.value || [];
  const items = rawItems.map(mapGraphMessage);

  return ok({ items });
}

export async function downloadAttachment(options: {
  entryId: string;
  index: number;
  destDir: string;
}): Promise<Result<{ path: string; name: string; size: number }>> {
  const endpoint = `/me/messages/${encodeURIComponent(options.entryId)}/attachments`;
  const res = await graphRequest<any>(endpoint);
  if (!res.ok) return res;

  const attachments = res.value.value || [];
  const att = attachments[options.index];
  if (!att) {
    return err(createError(ErrorCode.NOT_FOUND, `Attachment index ${options.index} not found.`));
  }

  if (!att.contentBytes) {
    return err(createError(ErrorCode.API_ERROR, 'Attachment has no raw bytes content.'));
  }

  fs.mkdirSync(options.destDir, { recursive: true });
  const filePath = path.join(options.destDir, att.name || `attachment_${options.index}`);
  fs.writeFileSync(filePath, Buffer.from(att.contentBytes, 'base64'));

  return ok({
    path: filePath,
    name: att.name,
    size: att.size,
  });
}

export async function createDraft(options: {
  to: string[];
  subject: string;
  body: string;
  cc?: string[];
  bcc?: string[];
  html?: boolean;
  attachments?: string[];
}): Promise<Result<{ entry_id: string }>> {
  const payload: any = {
    subject: options.subject,
    body: {
      contentType: options.html ? 'html' : 'text',
      content: options.body,
    },
    toRecipients: options.to.map(address => ({ emailAddress: { address } })),
    ccRecipients: (options.cc || []).map(address => ({ emailAddress: { address } })),
    bccRecipients: (options.bcc || []).map(address => ({ emailAddress: { address } })),
  };

  const res = await graphRequest<any>('/me/messages', {
    method: 'POST',
    body: payload,
  });
  if (!res.ok) return res;

  const messageId = res.value.Id || res.value.id;

  if (options.attachments && options.attachments.length > 0) {
    for (const filePath of options.attachments) {
      if (!fs.existsSync(filePath)) continue;
      const fileBytes = fs.readFileSync(filePath).toString('base64');
      const fileName = path.basename(filePath);
      await graphRequest(`/me/messages/${encodeURIComponent(messageId)}/attachments`, {
        method: 'POST',
        body: {
          '@odata.type': '#microsoft.graph.fileAttachment',
          name: fileName,
          contentBytes: fileBytes,
        },
      });
    }
  }

  return ok({ entry_id: messageId });
}

export async function sendDraft(options: { entryId: string }): Promise<Result<void>> {
  const res = await graphRequest(`/me/messages/${encodeURIComponent(options.entryId)}/send`, {
    method: 'POST',
  });
  if (!res.ok) return res;
  return ok(undefined);
}

function prependHtmlBody(existingHtml: string, replyHtml: string): string {
  if (!existingHtml) return replyHtml;
  const bodyTagMatch = existingHtml.match(/<body[^>]*>/i);
  if (bodyTagMatch && bodyTagMatch.index !== undefined) {
    const insertAt = bodyTagMatch.index + bodyTagMatch[0].length;
    return `${existingHtml.slice(0, insertAt)}${replyHtml}<br><br>${existingHtml.slice(insertAt)}`;
  }
  return `${replyHtml}<br><br>${existingHtml}`;
}

export async function replyMail(options: {
  entryId: string;
  body: string;
  replyAll?: boolean;
  html?: boolean;
  send?: boolean;
}): Promise<Result<{ entry_id: string; sent: boolean }>> {
  const action = options.replyAll ? 'createReplyAll' : 'createReply';
  const draftRes = await graphRequest<any>(`/me/messages/${encodeURIComponent(options.entryId)}/${action}`, {
    method: 'POST',
    body: options.html ? undefined : { comment: options.body },
  });
  if (!draftRes.ok) return draftRes;

  const replyDraftId = draftRes.value.Id || draftRes.value.id;

  if (options.html) {
    const existingBody = (draftRes.value.Body || draftRes.value.body)?.Content
      ?? (draftRes.value.Body || draftRes.value.body)?.content
      ?? '';
    const updateRes = await graphRequest(`/me/messages/${encodeURIComponent(replyDraftId)}`, {
      method: 'PATCH',
      body: {
        body: {
          contentType: 'html',
          content: prependHtmlBody(existingBody, options.body),
        },
      },
    });
    if (!updateRes.ok) return updateRes;
  }

  if (options.send) {
    const sendRes = await sendDraft({ entryId: replyDraftId });
    if (!sendRes.ok) return sendRes;
    return ok({ entry_id: replyDraftId, sent: true });
  }

  return ok({ entry_id: replyDraftId, sent: false });
}

export async function moveMail(options: { entryId: string; folder: string }): Promise<Result<void>> {
  const res = await graphRequest(`/me/messages/${encodeURIComponent(options.entryId)}/move`, {
    method: 'POST',
    body: { destinationId: options.folder },
  });
  if (!res.ok) return res;
  return ok(undefined);
}

export async function markRead(options: { entryId: string; unread?: boolean }): Promise<Result<void>> {
  const res = await graphRequest(`/me/messages/${encodeURIComponent(options.entryId)}`, {
    method: 'PATCH',
    body: { isRead: !options.unread },
  });
  if (!res.ok) return res;
  return ok(undefined);
}

export async function flagMail(options: { entryId: string; flagStatus?: string }): Promise<Result<void>> {
  const res = await graphRequest(`/me/messages/${encodeURIComponent(options.entryId)}`, {
    method: 'PATCH',
    body: { flag: { flagStatus: options.flagStatus ?? 'flagged' } },
  });
  if (!res.ok) return res;
  return ok(undefined);
}
