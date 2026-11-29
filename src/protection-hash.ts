import { sha1 } from '@noble/hashes/legacy';
import { sha256 } from '@noble/hashes/sha256';
import { sha384, sha512 } from '@noble/hashes/sha512';

const hashes = { 'SHA-1': sha1, 'SHA-256': sha256, 'SHA-384': sha384, 'SHA-512': sha512 };
export type ExcelHashAlgorithm = keyof typeof hashes;
export type ExcelHashInput = { password: string; algorithm: ExcelHashAlgorithm; salt: string; iterations: number };

export function computeExcelPasswordHash({ password, algorithm, salt, iterations }: ExcelHashInput) {
  const hash = hashes[algorithm];
  const saltBytes = Uint8Array.from(atob(salt), char => char.charCodeAt(0));
  const first = new Uint8Array(saltBytes.length + password.length * 2);
  first.set(saltBytes);
  const characters = new DataView(first.buffer, saltBytes.length);
  for (let index = 0; index < password.length; index++) characters.setUint16(index * 2, password.charCodeAt(index), true);
  let digest = hash(first);
  const block = new Uint8Array(digest.length + 4);
  const counter = new DataView(block.buffer, digest.length);
  for (let index = 0; index < iterations; index++) {
    block.set(digest);
    counter.setUint32(0, index, true);
    digest = hash(block);
  }
  return btoa(String.fromCharCode(...digest));
}
