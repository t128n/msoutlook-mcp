import { describe, it, expect, vi, beforeEach } from 'vitest';
import { ok, err } from '../types/result.js';
import { ErrorCode, createError } from '../types/errors.js';

const mockExtractGraphToken = vi.fn();
const mockExtractOutlookServiceToken = vi.fn();
const mockExtractSubstrateToken = vi.fn();
const mockRefreshCoreTokens = vi.fn();

vi.mock('../auth/token-extractor.js', async () => {
  const actual = await vi.importActual<typeof import('../auth/token-extractor.js')>('../auth/token-extractor.js');
  return {
    ...actual,
    extractGraphToken: mockExtractGraphToken,
    extractOutlookServiceToken: mockExtractOutlookServiceToken,
    extractSubstrateToken: mockExtractSubstrateToken,
  };
});

vi.mock('../auth/token-refresh.js', () => ({
  refreshCoreTokens: mockRefreshCoreTokens,
}));

const { requireApiTokenAsync } = await import('./auth-guards.js');

function makeJwt(aud: string, scp: string, expOffsetSec = 3600) {
  const header = Buffer.from(JSON.stringify({ alg: 'none', typ: 'JWT' })).toString('base64url');
  const payload = Buffer.from(JSON.stringify({
    aud,
    scp,
    exp: Math.floor(Date.now() / 1000) + expOffsetSec,
  })).toString('base64url');
  return `${header}.${payload}.sig`;
}

describe('auth-guards', () => {
  beforeEach(() => {
    vi.clearAllMocks();
    mockExtractGraphToken.mockReturnValue(null);
    mockExtractOutlookServiceToken.mockReturnValue(null);
    mockExtractSubstrateToken.mockReturnValue(null);
  });

  it('refreshes instead of falling back to a mail-less Graph token when Outlook service token is expired', async () => {
    const chatOnlyGraph = makeJwt('https://graph.microsoft.com', 'Chat.Read User.Read');
    const freshOutlook = makeJwt('https://outlook.office.com/', 'Mail.ReadWrite Calendars.ReadWrite');
    const future = new Date(Date.now() + 3600_000);

    mockExtractOutlookServiceToken
      .mockReturnValueOnce(null)
      .mockReturnValueOnce({ token: freshOutlook, expiry: future });
    mockExtractGraphToken.mockReturnValue({ token: chatOnlyGraph, expiry: future });
    mockRefreshCoreTokens.mockResolvedValue(ok(undefined));

    const result = await requireApiTokenAsync();

    expect(mockRefreshCoreTokens).toHaveBeenCalledTimes(1);
    expect(result).toEqual(ok({
      token: freshOutlook,
      baseUrl: 'https://outlook.office.com/api/v2.0',
    }));
  });

  it('returns refresh error rather than a mail-less Graph token if refresh fails', async () => {
    const chatOnlyGraph = makeJwt('https://graph.microsoft.com', 'Chat.Read User.Read');
    const future = new Date(Date.now() + 3600_000);

    mockExtractOutlookServiceToken.mockReturnValue(null);
    mockExtractGraphToken.mockReturnValue({ token: chatOnlyGraph, expiry: future });
    const authErr = createError(ErrorCode.AUTH_EXPIRED, 'Token refresh failed');
    mockRefreshCoreTokens.mockResolvedValue(err(authErr));

    const result = await requireApiTokenAsync();

    expect(mockRefreshCoreTokens).toHaveBeenCalledTimes(1);
    expect(result).toEqual(err(authErr));
  });

  it('uses Graph token directly without refreshing when it carries Mail scopes', async () => {
    const mailGraph = makeJwt('https://graph.microsoft.com', 'Mail.ReadWrite User.Read');
    const future = new Date(Date.now() + 3600_000);

    mockExtractOutlookServiceToken.mockReturnValue(null);
    mockExtractGraphToken.mockReturnValue({ token: mailGraph, expiry: future });

    const result = await requireApiTokenAsync();

    expect(mockRefreshCoreTokens).not.toHaveBeenCalled();
    expect(result).toEqual(ok({
      token: mailGraph,
      baseUrl: 'https://graph.microsoft.com/v1.0',
    }));
  });
});
