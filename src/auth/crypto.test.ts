import { describe, it, expect } from 'vitest';
import { encrypt, decrypt } from './crypto.js';

describe('crypto', () => {
  it('encrypts and decrypts text correctly', () => {
    const text = 'test-secret-payload-12345';
    const encrypted = encrypt(text);
    expect(encrypted.iv).toHaveLength(32);
    expect(encrypted.tag).toHaveLength(32);
    expect(encrypted.version).toBe(1);

    const decrypted = decrypt(encrypted);
    expect(decrypted).toBe(text);
  });

  it('fails decryption if data is tampered', () => {
    const text = 'hello world';
    const encrypted = encrypt(text);
    encrypted.content = encrypted.content.replace(/^[0-9a-f]/, c => (c === 'a' ? 'b' : 'a'));
    expect(() => decrypt(encrypted)).toThrow();
  });
});
