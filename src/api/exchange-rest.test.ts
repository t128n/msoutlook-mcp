import { describe, it, expect } from 'vitest';
import { isExchangeRestBaseUrl, toExchangeRestPayload } from './exchange-rest.js';

describe('exchange-rest', () => {
  it('detects Exchange REST base URL', () => {
    expect(isExchangeRestBaseUrl('https://outlook.office.com/api/v2.0')).toBe(true);
    expect(isExchangeRestBaseUrl('https://graph.microsoft.com/v1.0')).toBe(false);
  });

  it('converts message draft and reply payloads to PascalCase', () => {
    const payload = {
      subject: 'Test',
      body: { contentType: 'text', content: 'Hello' },
      toRecipients: [{ emailAddress: { address: 'a@example.com' } }],
      ccRecipients: [],
    };
    expect(toExchangeRestPayload(payload)).toEqual({
      Subject: 'Test',
      Body: { ContentType: 'Text', Content: 'Hello' },
      ToRecipients: [{ EmailAddress: { Address: 'a@example.com' } }],
      CcRecipients: [],
    });
  });

  it('maps html contentType, fileAttachment odata type, flagStatus, and comment', () => {
    expect(toExchangeRestPayload({ comment: 'Reply text' })).toEqual({ Comment: 'Reply text' });
    expect(
      toExchangeRestPayload({
        body: { contentType: 'html', content: '<p>Hi</p>' },
        flag: { flagStatus: 'flagged' },
      }),
    ).toEqual({
      Body: { ContentType: 'HTML', Content: '<p>Hi</p>' },
      Flag: { FlagStatus: 'Flagged' },
    });
    expect(
      toExchangeRestPayload({
        '@odata.type': '#microsoft.graph.fileAttachment',
        name: 'a.txt',
        contentBytes: 'abc',
      }),
    ).toEqual({
      '@odata.type': '#Microsoft.OutlookServices.FileAttachment',
      Name: 'a.txt',
      ContentBytes: 'abc',
    });
  });
});
