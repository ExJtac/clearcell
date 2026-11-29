import { concatBytes } from '@noble/hashes/utils';
import { CFB } from 'xlsx';
import { utf16le } from './excel-hash';

const strongEncryptionDataSpace = 'StrongEncryptionDataSpace';
const strongEncryptionTransform = 'StrongEncryptionTransform';
const dataSpaces = '\u0006DataSpaces/';

export function littleEndianWords(...values: number[]) {
  const bytes = new Uint8Array(values.length * 4);
  const view = new DataView(bytes.buffer);
  values.forEach((value, index) => view.setUint32(index * 4, value, true));
  return bytes;
}

function sizedUnicode(text: string) {
  const bytes = utf16le(text);
  return concatBytes(littleEndianWords(bytes.length), bytes, new Uint8Array((4 - bytes.length % 4) % 4));
}

export function writeEncryptedOfficeContainer(info: Uint8Array, payload: Uint8Array) {
  // [MS-OFFCRYPTO] sections 2.1.5–2.1.9 and 2.3.4.1–2.3.4.3.
  const file = CFB.utils.cfb_new();
  const add = (path: string, bytes: Uint8Array) => CFB.utils.cfb_add(file, path, bytes);
  const version = littleEndianWords(1, 1, 1);
  add(dataSpaces + 'Version', concatBytes(sizedUnicode('Microsoft.Container.DataSpaces'), version));
  const references = concatBytes(littleEndianWords(1, 0), sizedUnicode('EncryptedPackage'), sizedUnicode(strongEncryptionDataSpace));
  add(dataSpaces + 'DataSpaceMap', concatBytes(littleEndianWords(8, 1, references.length + 4), references));
  add(dataSpaces + 'DataSpaceInfo/' + strongEncryptionDataSpace, concatBytes(littleEndianWords(8, 1), sizedUnicode(strongEncryptionTransform)));
  const transform = sizedUnicode('{FF9A3F03-56EF-4613-BDD5-5A41C1D07246}');
  add(dataSpaces + `TransformInfo/${strongEncryptionTransform}/\u0006Primary`, concatBytes(
    littleEndianWords(transform.length + 8, 1), transform, sizedUnicode('Microsoft.Container.EncryptionTransform'),
    version, littleEndianWords(0, 0, 0, 4),
  ));
  add('EncryptionInfo', info);
  add('EncryptedPackage', payload);
  return Uint8Array.from(CFB.write(file, { type: 'array' }) as Uint8Array).buffer;
}
