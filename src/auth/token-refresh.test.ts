import { describe, it, expect, vi, beforeEach } from 'vitest';
import { ok, err } from '../types/result.js';
import { ErrorCode, createError } from '../types/errors.js';

const mockRefreshTokensViaHttp = vi.fn();
const mockExtractGraphToken = vi.fn();
const mockExtractOutlookServiceToken = vi.fn();
const mockExtractSubstrateToken = vi.fn();
const mockCreateBrowserContext = vi.fn();

vi.mock('./token-refresh-http.js', () => ({
  refreshTokensViaHttp: mockRefreshTokensViaHttp,
}));

vi.mock('./token-extractor.js', () => ({
  extractGraphToken: mockExtractGraphToken,
  extractOutlookServiceToken: mockExtractOutlookServiceToken,
  extractSubstrateToken: mockExtractSubstrateToken,
}));

vi.mock('./session-store.js', () => ({
  clearTokenCache: vi.fn(),
}));

vi.mock('../browser/context.js', () => ({
  createBrowserContext: mockCreateBrowserContext,
  closeBrowser: vi.fn(),
}));

vi.mock('../browser/auth.js', () => ({
  ensureAuthenticated: vi.fn(),
}));

const { refreshCoreTokens } = await import('./token-refresh.js');

describe('token-refresh', () => {
  beforeEach(() => {
    vi.clearAllMocks();
    mockExtractGraphToken.mockReturnValue(null);
    mockExtractOutlookServiceToken.mockReturnValue(null);
    mockExtractSubstrateToken.mockReturnValue(null);
  });

  it('requests outlook, graph, and substrate tokens via HTTP refresh', async () => {
    mockRefreshTokensViaHttp.mockResolvedValue(ok(undefined));
    mockExtractOutlookServiceToken.mockReturnValue({
      token: 'outlook-tok',
      expiry: new Date(Date.now() + 3600_000),
    });

    const result = await refreshCoreTokens();

    expect(result).toEqual(ok(undefined));
    expect(mockRefreshTokensViaHttp).toHaveBeenCalledWith(['outlook', 'graph', 'substrate']);
    expect(mockCreateBrowserContext).not.toHaveBeenCalled();
  });

  it('falls back to browser when HTTP refresh fails', async () => {
    mockRefreshTokensViaHttp.mockResolvedValue(err(createError(ErrorCode.AUTH_EXPIRED, 'expired')));
    mockCreateBrowserContext.mockRejectedValue(new Error('no browser in test'));

    const result = await refreshCoreTokens();

    expect(result.ok).toBe(false);
    expect(mockCreateBrowserContext).toHaveBeenCalledTimes(1);
  });
});
