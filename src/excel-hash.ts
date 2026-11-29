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

export function spinExcelPasswordHash(algorithm: ExcelHashAlgorithm, salt: Uint8Array, password: string, spins: number, order: 'prefix' | 'suffix') {
  const hash = excelHashes[algorithm];
  let digest = hash(concatBytes(salt, utf16le(password)));
  const input = new Uint8Array(digest.length + 4);
  const counter = new DataView(input.buffer, order === 'prefix' ? 0 : digest.length, 4);
  const digestOffset = order === 'prefix' ? 4 : 0;
  for (let index = 0; index < spins; index++) {
    counter.setUint32(0, index, true);
    input.set(digest, digestOffset);
    digest = hash(input);
  }
  return digest;
}
