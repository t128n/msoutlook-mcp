import { describe, it, expect } from 'vitest';
import { createTools } from './index.js';
import { Guardrails } from '../config/guardrails.js';
import { appPaths } from '../config/paths.js';

describe('Tool Registry', () => {
  const paths = appPaths();
  const guardrails = new Guardrails({
    version: 1,
    allow_send: false,
  });

  const toolContext = {
    guardrails,
    paths,
    version: '0.3.1',
    now: () => new Date(),
  };

  const registry = createTools(toolContext);

  it('registers all 27 core tools plus auth tools', () => {
    const tools = registry.list();
    const names = tools.map(t => t.name);

    // Auth tools
    expect(names).toContain('outlook_login');
    expect(names).toContain('outlook_status');

    // Mail read
    expect(names).toContain('whoami');
    expect(names).toContain('list_folders');
    expect(names).toContain('list_mail');
    expect(names).toContain('read_mail');
    expect(names).toContain('search_mail');
    expect(names).toContain('download_attachment');

    // Mail write
    expect(names).toContain('create_draft');
    expect(names).toContain('send_draft');
    expect(names).toContain('reply_mail');
    expect(names).toContain('move_mail');
    expect(names).toContain('mark_read');
    expect(names).toContain('flag_mail');

    // Health
    expect(names).toContain('health_check');
    expect(names).toContain('guardrails_status');

    // Calendar
    expect(names).toContain('list_events');
    expect(names).toContain('read_event');
    expect(names).toContain('find_freeslots');
    expect(names).toContain('find_freeslots_multi');
    expect(names).toContain('create_event_draft');
    expect(names).toContain('send_event_invites');
    expect(names).toContain('respond_meeting');

    // Rules
    expect(names).toContain('list_rules');
    expect(names).toContain('create_rule');
    expect(names).toContain('toggle_rule');
    expect(names).toContain('delete_rule');

    // Contacts
    expect(names).toContain('search_contacts');
    expect(names).toContain('get_contact_details');

    expect(tools.length).toBe(29); // 27 original + 2 auth
  });

  it('returns simplified guardrails_status without allowlist fields', async () => {
    const res = await registry.call('guardrails_status', {});
    expect(res.isError).toBeFalsy();
    expect(res.data).toMatchObject({
      allow_send_direct: false,
    });
    expect((res.data as Record<string, unknown>).allowed_recipients).toBeUndefined();
    expect((res.data as Record<string, unknown>).allowed_send_on_behalf_of).toBeUndefined();
  });

  it('blocks send_draft when confirm is false', async () => {
    const res = await registry.call('send_draft', {
      entry_id: 'draft123',
      confirm: false,
    });
    expect(res.isError).toBe(true);
    expect((res.data as any).error).toBe('CONFIRM_REQUIRED');
  });

  it('blocks send_draft when allow_send is off', async () => {
    const res = await registry.call('send_draft', {
      entry_id: 'draft123',
      confirm: true,
    });
    expect(res.isError).toBe(true);
    expect((res.data as any).error).toBe('ALLOW_SEND_DISABLED');
  });
});
