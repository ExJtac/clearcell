import { cbc } from '@noble/ciphers/aes.js';
import { equalBytes } from '@noble/ciphers/utils.js';
import { hmac } from '@noble/hashes/hmac';
import { concatBytes } from '@noble/hashes/utils';
import { isCompoundFile, openCompoundFile } from './compound-file';
import { littleEndianWords, writeEncryptedOfficeContainer } from './excel-encryption-container';
import { decryptStandardEncryption, readStandardEncryption } from './excel-encryption-standard';
import { excelHashes, spinExcelPasswordHash, type ExcelHashAlgorithm } from './excel-hash';
import { scanXml, type XmlTag } from './xlsx-package';

const encryptionNamespace = 'http://schemas.microsoft.com/office/2006/encryption';
const passwordNamespace = 'http://schemas.microsoft.com/office/2006/keyEncryptor/password';
const blockSize = 16;
const segmentSize = 4096;
const maxSpinCount = 10_000_000;
const blockKeys = {
  verifier: Uint8Array.of(0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79),
  verifierHash: Uint8Array.of(0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e),
  key: Uint8Array.of(0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6),
  hmacKey: Uint8Array.of(0x5f, 0xb2, 0xad, 0x01, 0x0c, 0xb9, 0xe1, 0xf6),
  hmacValue: Uint8Array.of(0xa0, 0x67, 0x7f, 0x02, 0xb2, 0x2c, 0x84, 0x33),
};

type Parameters = { algorithm: ExcelHashAlgorithm; keyBytes: number; salt: Uint8Array };
type Descriptor = {
  kind: 'agile';
  payload: Parameters;
  password: Parameters & { spins: number; verifier: Uint8Array; verifierHash: Uint8Array; key: Uint8Array };
  integrity: { key: Uint8Array; value: Uint8Array };
};

const aligned = (size: number) => Math.ceil(size / blockSize) * blockSize;
const bytesView = (bytes: Uint8Array) => new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
const base64 = (bytes: Uint8Array) => btoa(String.fromCharCode(...bytes));
const unsupported = () => new Error('This Excel password encryption method is unsupported.');
const invalid = () => new Error('The encrypted Excel file has invalid encryption metadata.');

function resize(bytes: Uint8Array, length: number, padding: number) {
  if (bytes.length >= length) return bytes.subarray(0, length);
  const padded = new Uint8Array(length);
  if (padding) padded.fill(padding, bytes.length);
  padded.set(bytes);
  return padded;
}

function decodeField(attributes: XmlTag['tag']['attributes'], name: string, length?: number) {
  const encoded = attributes[name]?.value;
  if (!encoded || encoded.length > 172) throw invalid();
  const decoded = Uint8Array.from(atob(encoded), value => value.charCodeAt(0));
  if (length === undefined ? !decoded.length || decoded.length % blockSize !== 0 : decoded.length !== length) throw invalid();
  return decoded;
}

function parameters(attributes: XmlTag['tag']['attributes']): Parameters {
  const value = (name: string) => attributes[name]?.value;
  const algorithm = value('hashAlgorithm')?.replace(/^SHA(?=\d)/, 'SHA-') as ExcelHashAlgorithm | undefined;
  const bits = Number(value('keyBits'));
  if (!algorithm || !Object.hasOwn(excelHashes, algorithm) || ![128, 192, 256].includes(bits)
    || value('cipherAlgorithm') !== 'AES' || value('cipherChaining') !== 'ChainingModeCBC') throw unsupported();
  const saltSize = Number(value('saltSize'));
  if (Number(value('blockSize')) !== blockSize || Number(value('hashSize')) !== excelHashes[algorithm].outputLen
    || !Number.isInteger(saltSize) || saltSize < 1 || saltSize > 64) throw invalid();
  return { algorithm, keyBytes: bits / 8, salt: decodeField(attributes, 'saltValue', saltSize) };
}

function parseDescriptor(info: Uint8Array): Descriptor | ReturnType<typeof readStandardEncryption> {
  if (info.length < 8 || info.length > 64_000) throw invalid();
  const view = bytesView(info);
  const major = view.getUint16(0, true);
  const minor = view.getUint16(2, true);
  if (minor === 2 && [2, 3, 4].includes(major)) return readStandardEncryption(info);
  if (major !== 4 || minor !== 4) throw unsupported();
  if (view.getUint32(4, true) !== 0x40) throw invalid();
  let payload: Descriptor['payload'] | undefined;
  let password: Descriptor['password'] | undefined;
  let integrity: Descriptor['integrity'] | undefined;
  let passwordKey = false;
  scanXml(new TextDecoder('utf-8', { fatal: true }).decode(info.subarray(8)), ({ tag, depth }) => {
    const attributes = tag.attributes;
    if (depth === 0 && (tag.local !== 'encryption' || tag.uri !== encryptionNamespace)) throw invalid();
    if (depth === 1 && tag.uri === encryptionNamespace) {
      if (tag.local === 'keyData') {
        if (payload) throw invalid();
        payload = parameters(attributes);
      }
      if (tag.local === 'dataIntegrity') {
        if (integrity) throw invalid();
        integrity = { key: decodeField(attributes, 'encryptedHmacKey'), value: decodeField(attributes, 'encryptedHmacValue') };
      }
    }
    if (depth === 2) passwordKey = tag.uri === encryptionNamespace && tag.local === 'keyEncryptor' && attributes.uri?.value === passwordNamespace;
    if (depth !== 3 || !passwordKey || tag.uri !== passwordNamespace || tag.local !== 'encryptedKey') return;
    if (password) throw invalid();
    const options = parameters(attributes);
    const spins = Number(attributes.spinCount?.value);
    if (!Number.isInteger(spins) || spins < 0 || spins > maxSpinCount) throw invalid();
    password = {
      ...options, spins,
      verifier: decodeField(attributes, 'encryptedVerifierHashInput', aligned(options.salt.length)),
      verifierHash: decodeField(attributes, 'encryptedVerifierHashValue', aligned(excelHashes[options.algorithm].outputLen)),
      key: decodeField(attributes, 'encryptedKeyValue'),
    };
  });
  if (!password) throw unsupported();
  if (!payload || !integrity || password.key.length !== aligned(payload.keyBytes)
    || integrity.value.length !== aligned(excelHashes[payload.algorithm].outputLen)) throw invalid();
  return { kind: 'agile', payload, password, integrity };
}

function passwordKeys(options: Parameters, spins: number, password: string) {
  const hash = excelHashes[options.algorithm];
  const digest = spinExcelPasswordHash(options.algorithm, options.salt, password, spins, 'prefix');
  return (blockKey: Uint8Array) => resize(hash(concatBytes(digest, blockKey)), options.keyBytes, 0x36);
}

function iv(params: Parameters, blockKey: Uint8Array) {
  return resize(excelHashes[params.algorithm](concatBytes(params.salt, blockKey)), blockSize, 0x36);
}

function encrypt(key: Uint8Array, vector: Uint8Array, bytes: Uint8Array) {
  return cbc(key, vector, { disablePadding: true }).encrypt(resize(bytes, aligned(bytes.length), 0));
}

function decrypt(key: Uint8Array, vector: Uint8Array, bytes: Uint8Array) {
  return cbc(key, vector, { disablePadding: true }).decrypt(bytes);
}

export function readEncryptedOfficePackage(bytes: Uint8Array) {
  if (!isCompoundFile(bytes)) return undefined;
  const file = openCompoundFile(bytes);
  if (!file.hasStream('EncryptionInfo') && !file.hasStream('EncryptedPackage')) return undefined;
  const descriptor = parseDescriptor(file.stream('EncryptionInfo'));
  const stream = file.stream('EncryptedPackage');
  if (stream.length < 8) throw invalid();
  const length = Number(bytesView(stream).getBigUint64(0, true));
  if (!Number.isSafeInteger(length) || length < 1 || aligned(length) !== stream.length - 8) throw invalid();
  return { descriptor, stream, length };
}

export function decryptExcelPackage(file: NonNullable<ReturnType<typeof readEncryptedOfficePackage>>, password: string): ArrayBuffer {
  if (file.descriptor.kind === 'standard') return decryptStandardEncryption(file.descriptor, password, file.stream, file.length);
  const { payload, password: wrapper, integrity } = file.descriptor;
  const key = passwordKeys(wrapper, wrapper.spins, password);
  const vector = resize(wrapper.salt, blockSize, 0x36);
  const verifier = decrypt(key(blockKeys.verifier), vector, wrapper.verifier).subarray(0, wrapper.salt.length);
  const verification = excelHashes[wrapper.algorithm](verifier);
  const expected = decrypt(key(blockKeys.verifierHash), vector, wrapper.verifierHash);
  if (!equalBytes(verification, expected.subarray(0, verification.length))) throw new Error('The Excel file password is incorrect.');
  const secret = decrypt(key(blockKeys.key), vector, wrapper.key).subarray(0, payload.keyBytes);
  const authKey = decrypt(secret, iv(payload, blockKeys.hmacKey), integrity.key);
  const authValue = decrypt(secret, iv(payload, blockKeys.hmacValue), integrity.value);
  const authentication = hmac(excelHashes[payload.algorithm], authKey, file.stream);
  if (!equalBytes(authentication, authValue.subarray(0, authentication.length))) throw new Error('The encrypted Excel file did not pass its integrity check.');

  const plain = new Uint8Array(file.length);
  for (let offset = 0, index = 0; offset < file.length; offset += segmentSize, index++) {
    const length = Math.min(segmentSize, file.length - offset);
    const cipher = file.stream.subarray(8 + offset, 8 + offset + aligned(length));
    plain.set(decrypt(secret, iv(payload, littleEndianWords(index)), cipher).subarray(0, length), offset);
  }
  return plain.buffer;
}

export function encryptExcelPackage(bytes: ArrayBuffer, password: string): ArrayBuffer {
  if (!password.length) throw new Error('Enter a password to encrypt the Excel file.');
  if (!bytes.byteLength) throw new Error('The Excel package is empty.');
  const random = (length: number) => crypto.getRandomValues(new Uint8Array(length));
  const payload: Parameters = { algorithm: 'SHA-512', keyBytes: 32, salt: random(16) };
  const wrapper: Parameters = { ...payload, salt: random(16) };
  const spins = 100_000;
  const secret = random(payload.keyBytes);
  const raw = new Uint8Array(bytes);
  const stream = new Uint8Array(8 + aligned(raw.length));
  bytesView(stream).setBigUint64(0, BigInt(raw.length), true);
  for (let offset = 0, index = 0; offset < raw.length; offset += segmentSize, index++) {
    stream.set(encrypt(secret, iv(payload, littleEndianWords(index)), raw.subarray(offset, offset + segmentSize)), 8 + offset);
  }

  const authKey = random(payload.salt.length);
  const authValue = hmac(excelHashes[payload.algorithm], authKey, stream);
  const hmacKey = encrypt(secret, iv(payload, blockKeys.hmacKey), authKey);
  const hmacValue = encrypt(secret, iv(payload, blockKeys.hmacValue), authValue);
  const verifier = random(wrapper.salt.length);
  const key = passwordKeys(wrapper, spins, password);
  const wrap = (blockKey: Uint8Array, value: Uint8Array) => base64(encrypt(key(blockKey), wrapper.salt, value));
  const attrs = (params: Parameters) => `saltSize="${params.salt.length}" blockSize="16" keyBits="${params.keyBytes * 8}" hashSize="64" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA512" saltValue="${base64(params.salt)}"`;
  const xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    + `<encryption xmlns="${encryptionNamespace}" xmlns:p="${passwordNamespace}"><keyData ${attrs(payload)}/>`
    + `<dataIntegrity encryptedHmacKey="${base64(hmacKey)}" encryptedHmacValue="${base64(hmacValue)}"/>`
    + `<keyEncryptors><keyEncryptor uri="${passwordNamespace}"><p:encryptedKey spinCount="${spins}" ${attrs(wrapper)}`
    + ` encryptedVerifierHashInput="${wrap(blockKeys.verifier, verifier)}" encryptedVerifierHashValue="${wrap(blockKeys.verifierHash, excelHashes[wrapper.algorithm](verifier))}"`
    + ` encryptedKeyValue="${wrap(blockKeys.key, secret)}"/></keyEncryptor></keyEncryptors></encryption>`;
  const info = concatBytes(Uint8Array.of(4, 0, 4, 0, 0x40, 0, 0, 0), new TextEncoder().encode(xml));
  return writeEncryptedOfficeContainer(info, stream);
}
