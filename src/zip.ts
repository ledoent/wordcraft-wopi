// Just enough of the zip format to look inside an office package: its entry names, and one
// entry's bytes. The central directory is the source of truth (local headers may defer sizes to a
// data descriptor). Zip64 isn't read: documents here are capped far below 4 GiB.

import { crc32, inflateRawSync } from 'node:zlib';

export interface ZipEntry {
  method: number;
  crc: number;
  compressedSize: number;
  size: number;
  localOffset: number;
}

const EOCD = 0x06054b50;
const CENTRAL = 0x02014b50;
const LOCAL = 0x04034b50;

/** The entries of zip `bytes` by name, or null if it isn't a zip. */
export function zipEntries(bytes: Uint8Array): Map<string, ZipEntry> | null {
  if (bytes.length < 22) return null;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  // The end-of-central-directory record: the last 22 bytes, or earlier by a comment of up to 64 KiB.
  let eocd = -1;
  for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 22 - 0xffff); i--) {
    if (view.getUint32(i, true) === EOCD) {
      eocd = i;
      break;
    }
  }
  if (eocd < 0) return null;
  const count = view.getUint16(eocd + 10, true);
  let p = view.getUint32(eocd + 16, true);
  const decoder = new TextDecoder();
  const entries = new Map<string, ZipEntry>();
  for (let n = 0; n < count; n++) {
    if (p + 46 > bytes.length || view.getUint32(p, true) !== CENTRAL) return null;
    const nameLength = view.getUint16(p + 28, true);
    const name = decoder.decode(bytes.subarray(p + 46, p + 46 + nameLength));
    entries.set(name, {
      method: view.getUint16(p + 10, true),
      crc: view.getUint32(p + 16, true),
      compressedSize: view.getUint32(p + 20, true),
      size: view.getUint32(p + 24, true),
      localOffset: view.getUint32(p + 42, true),
    });
    p += 46 + nameLength + view.getUint16(p + 30, true) + view.getUint16(p + 32, true);
  }
  return entries;
}

/** Entry `name`'s uncompressed bytes, or null if it is missing, too big, can't be read, or doesn't
 * match its size and checksum. */
export function zipEntry(bytes: Uint8Array, entries: Map<string, ZipEntry>, name: string, maxBytes = 64 * 1024 * 1024): Uint8Array | null {
  const e = entries.get(name);
  if (!e || e.size > maxBytes) return null;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const p = e.localOffset;
  if (p + 30 > bytes.length || view.getUint32(p, true) !== LOCAL) return null;
  const start = p + 30 + view.getUint16(p + 26, true) + view.getUint16(p + 28, true);
  const data = bytes.subarray(start, start + e.compressedSize);
  if (data.length !== e.compressedSize) return null;
  let out: Uint8Array | null = null;
  try {
    if (e.method === 0) out = data;
    else if (e.method === 8) out = inflateRawSync(data, { maxOutputLength: maxBytes });
  } catch {
    // Corrupt deflate data, or more than maxBytes once inflated.
  }
  return out && out.length === e.size && crc32(out) === e.crc ? out : null;
}
