/**
 * Inbox Rules API operations via Microsoft Graph.
 */

import { graphRequest, expectGraphList } from './graph-client.js';
import { type Result, ok, err } from '../types/result.js';

export interface InboxRule {
  id: string;
  display_name: string;
  sequence: number;
  is_enabled: boolean;
  conditions?: Record<string, unknown>;
  actions?: Record<string, unknown>;
}

export async function listRules(): Promise<Result<InboxRule[]>> {
  const res = await graphRequest<any>('/me/mailFolders/inbox/messageRules');
  if (!res.ok) return res;

  const listRes = expectGraphList(res.value, 'GET /me/mailFolders/inbox/messageRules');
  if (!listRes.ok) return listRes;

  const rules = listRes.value.map((r: any) => ({
    id: r.id,
    display_name: r.displayName || '',
    sequence: r.sequence || 1,
    is_enabled: Boolean(r.isEnabled),
    conditions: r.conditions,
    actions: r.actions,
  }));

  return ok(rules);
}

export async function createRule(options: {
  displayName: string;
  sequence?: number;
  conditions: Record<string, unknown>;
  actions: Record<string, unknown>;
}): Promise<Result<{ id: string }>> {
  const payload = {
    displayName: options.displayName,
    sequence: options.sequence ?? 1,
    isEnabled: true,
    conditions: options.conditions,
    actions: options.actions,
  };

  const res = await graphRequest<any>('/me/mailFolders/inbox/messageRules', {
    method: 'POST',
    body: payload,
  });
  if (!res.ok) return res;

  return ok({ id: res.value.id });
}

export async function toggleRule(options: {
  ruleId: string;
  enabled: boolean;
}): Promise<Result<void>> {
  const res = await graphRequest(`/me/mailFolders/inbox/messageRules/${encodeURIComponent(options.ruleId)}`, {
    method: 'PATCH',
    body: { isEnabled: options.enabled },
  });
  if (!res.ok) return res;
  return ok(undefined);
}

export async function deleteRule(options: { ruleId: string }): Promise<Result<void>> {
  const res = await graphRequest(`/me/mailFolders/inbox/messageRules/${encodeURIComponent(options.ruleId)}`, {
    method: 'DELETE',
  });
  if (!res.ok) return res;
  return ok(undefined);
}
