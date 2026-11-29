import { sha1 } from '@noble/hashes/legacy';
import { sha256 } from '@noble/hashes/sha256';
import { sha384, sha512 } from '@noble/hashes/sha512';
import { concatBytes } from '@noble/hashes/utils';

export const excelHashes = { 'SHA-1': sha1, 'SHA-256': sha256, 'SHA-384': sha384, 'SHA-512': sha512 };
export type ExcelHashAlgorithm = keyof typeof excelHashes;

export function utf16le(text: string) {
  const bytes = new Uint8Array(text.length * 2);
  const view = new DataView(bytes.buffer);
  for (let index = 0; index < text.length; index++) view.setUint16(index * 2, text.charCodeAt(index), true);
  return bytes;
}

export function saltedPasswordHash(algorithm: ExcelHashAlgorithm, salt: Uint8Array, password: string) {
  return excelHashes[algorithm](concatBytes(salt, utf16le(password)));
}
