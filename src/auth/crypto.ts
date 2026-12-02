/**
 * Encryption utilities for credential storage.
 *
 * Uses machine-specific key derivation to encrypt sensitive data at rest.
 */

import * as crypto from 'crypto';
import * as os from 'os';
import { CREDENTIAL_SALT } from '../constants.js';

const ALGORITHM = 'aes-256-gcm';

let cachedKey: Buffer | null = null;

function deriveKey(): Buffer {
  if (cachedKey) return cachedKey;
  const machineId = `${os.hostname()}:${os.userInfo().username}`;
  cachedKey = crypto.scryptSync(machineId, CREDENTIAL_SALT, 32);
  return cachedKey;
}

export interface EncryptedData {
  iv: string;
  content: string;
  tag: string;
  version: number;
}

export function encrypt(plaintext: string): EncryptedData {
  const key = deriveKey();
  const iv = crypto.randomBytes(16);
  const cipher = crypto.createCipheriv(ALGORITHM, key, iv);

  let encrypted = cipher.update(plaintext, 'utf8', 'hex');
  encrypted += cipher.final('hex');

  const tag = cipher.getAuthTag();

  return {
    iv: iv.toString('hex'),
    content: encrypted,
    tag: tag.toString('hex'),
    version: 1,
  };
}

export function decrypt(data: EncryptedData): string {
  if (data.version !== 1) {
    throw new Error(`Unsupported encryption version: ${data.version}`);
  }

  const key = deriveKey();
  const iv = Buffer.from(data.iv, 'hex');
  const tag = Buffer.from(data.tag, 'hex');

  const decipher = crypto.createDecipheriv(ALGORITHM, key, iv);
  decipher.setAuthTag(tag);

  let decrypted = decipher.update(data.content, 'hex', 'utf8');
  decrypted += decipher.final('utf8');

  return decrypted;
}
