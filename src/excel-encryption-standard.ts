import { ecb } from '@noble/ciphers/aes.js';
import { equalBytes } from '@noble/ciphers/utils.js';
import { concatBytes } from '@noble/hashes/utils';
import { excelHashes, spinExcelPasswordHash } from './excel-hash';

type StandardEncryption = {
  kind: 'standard'; salt: Uint8Array; keyBytes: number; verifier: Uint8Array; verifierHash: Uint8Array;
};

export function readStandardEncryption(info: Uint8Array): StandardEncryption {
  // [MS-OFFCRYPTO] sections 2.3.4.5 and 2.3.4.8.
  const invalid = () => new Error('The encrypted Excel file has invalid Standard Encryption metadata.');
  if (info.length < 44) throw invalid();
  const view = new DataView(info.buffer, info.byteOffset, info.byteLength);
  if (view.getUint32(4, true) !== 0x24 || view.getUint32(12, true) !== 0x24) {
    throw new Error('This Excel password encryption method is unsupported.');
  }
  const headerSize = view.getUint32(8, true);
  const headerEnd = 12 + headerSize;
  const keyBits = view.getUint32(28, true);
  const algorithm = view.getUint32(20, true);
  if (![128, 192, 256].includes(keyBits) || algorithm !== 0x660e + (keyBits - 128) / 64
    || view.getUint32(24, true) !== 0x8004) throw new Error('This Excel password encryption method is unsupported.');
  if (headerSize < 32 || headerEnd + 72 > info.length || view.getUint32(16, true) !== 0
    || view.getUint32(headerEnd, true) !== 16 || view.getUint32(headerEnd + 36, true) !== 20) throw invalid();
  return {
    kind: 'standard', keyBytes: keyBits / 8, salt: info.subarray(headerEnd + 4, headerEnd + 20),
    verifier: info.subarray(headerEnd + 20, headerEnd + 36), verifierHash: info.subarray(headerEnd + 40, headerEnd + 72),
  };
}

export function decryptStandardEncryption(descriptor: StandardEncryption, password: string, stream: Uint8Array, length: number): ArrayBuffer {
  // The verifier uses the same SHA-1-derived key as the package's AES-ECB blocks.
  const sha1 = excelHashes['SHA-1'];
  const digest = spinExcelPasswordHash('SHA-1', descriptor.salt, password, 50_000, 'prefix');
  const finalHash = sha1(concatBytes(digest, new Uint8Array(4)));
  const expand = (constant: number) => {
    const block = new Uint8Array(64).fill(constant);
    finalHash.forEach((value, index) => { block[index] ^= value; });
    return sha1(block);
  };
  const key = concatBytes(expand(0x36), expand(0x5c)).subarray(0, descriptor.keyBytes);
  const cipher = ecb(key, { disablePadding: true });
  const actual = sha1(cipher.decrypt(descriptor.verifier));
  const expected = cipher.decrypt(descriptor.verifierHash).subarray(0, actual.length);
  if (!equalBytes(actual, expected)) throw new Error('The Excel file password is incorrect.');
  return Uint8Array.from(cipher.decrypt(stream.subarray(8)).subarray(0, length)).buffer;
}
