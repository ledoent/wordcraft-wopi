// WOPI proof keys: the client signs every WOPI request so the host can tell it came from the
// office server it trusts, not from anyone holding an access token. richdocuments verifies
// X-WOPI-Proof whenever discovery publishes a <proof-key> (lib/Middleware/WOPIMiddleware.php),
// against `getAbsoluteURL(getRequestUri())`, so the URL signed is exactly the URL requested.
//
// Signed bytes (lib/Service/ProofKeyService.php constructProof, and Microsoft's spec):
//   int32BE(len(token)) ‖ token ‖ int32BE(len(url)) ‖ UPPER(url) ‖ int32BE(8) ‖ int64BE(ticks)
// signed RSA-SHA256 with PKCS#1 v1.5 padding.

import { createPrivateKey, createPublicKey, createSign, createVerify, type KeyObject } from 'node:crypto';

/** .NET ticks (100 ns since 0001-01-01) between that epoch and the Unix one. */
const EPOCH_OFFSET_TICKS = 621355968000000000n;

export function ticks(nowMs: number): bigint {
  return BigInt(nowMs) * 10000n + EPOCH_OFFSET_TICKS;
}

export function proofBytes(accessToken: string, url: string, timestamp: bigint): Buffer {
  const token = Buffer.from(accessToken, 'utf8');
  const upper = Buffer.from(url.toUpperCase(), 'utf8');
  const parts = [
    int32(token.length),
    token,
    int32(Buffer.byteLength(url, 'utf8')),
    upper,
    int32(8),
    Buffer.alloc(8),
  ];
  parts[5]!.writeBigInt64BE(timestamp);
  return Buffer.concat(parts);
}

function int32(n: number): Buffer {
  const b = Buffer.alloc(4);
  b.writeUInt32BE(n);
  return b;
}

interface PublicParts {
  modulus: string;
  exponent: string;
  value: string;
}

function publicParts(key: KeyObject): PublicParts {
  const jwk = createPublicKey(key).export({ format: 'jwk' });
  const n = Buffer.from(jwk.n!, 'base64url');
  const e = Buffer.from(jwk.e!, 'base64url');
  return { modulus: n.toString('base64'), exponent: e.toString('base64'), value: cspBlob(n, e).toString('base64') };
}

/** A Windows CryptoAPI PUBLICKEYBLOB, the `value` attribute Office and Collabora publish:
 * BLOBHEADER { PUBLICKEYBLOB, CUR_BLOB_VERSION, 0, CALG_RSA_KEYX } then RSAPUBKEY { "RSA1",
 * bit length, public exponent } then the modulus, little-endian. */
function cspBlob(n: Buffer, e: Buffer): Buffer {
  const header = Buffer.from([0x06, 0x02, 0x00, 0x00, 0x00, 0xa4, 0x00, 0x00]);
  const rsapubkey = Buffer.alloc(12);
  rsapubkey.write('RSA1', 0, 'latin1');
  rsapubkey.writeUInt32LE(n.length * 8, 4);
  rsapubkey.writeUInt32LE(Number(BigInt(`0x${e.toString('hex')}`)), 8);
  return Buffer.concat([header, rsapubkey, Buffer.from(n).reverse()]);
}

export class ProofKeys {
  private readonly current: KeyObject;
  private readonly old: KeyObject;
  private readonly currentParts: PublicParts;
  private readonly oldParts: PublicParts;

  /** `oldPem`: the key being rotated out; without one, the current key stands in for it. */
  constructor(currentPem: string, oldPem: string | null = null) {
    this.current = createPrivateKey(currentPem);
    this.old = oldPem ? createPrivateKey(oldPem) : this.current;
    if (this.current.asymmetricKeyType !== 'rsa' || this.old.asymmetricKeyType !== 'rsa') throw new Error('WOPI proof keys must be RSA');
    this.currentParts = publicParts(this.current);
    this.oldParts = publicParts(this.old);
  }

  /** The <proof-key> attributes for discovery. */
  discoveryAttributes(): Record<string, string> {
    return {
      value: this.currentParts.value,
      modulus: this.currentParts.modulus,
      exponent: this.currentParts.exponent,
      oldvalue: this.oldParts.value,
      oldmodulus: this.oldParts.modulus,
      oldexponent: this.oldParts.exponent,
    };
  }

  /** The headers that prove a request to `url` (the full URL, query included). */
  headers(url: string, accessToken: string, nowMs = Date.now()): Record<string, string> {
    const ts = ticks(nowMs);
    const data = proofBytes(accessToken, url, ts);
    return {
      'X-WOPI-TimeStamp': ts.toString(),
      'X-WOPI-Proof': sign(this.current, data),
      'X-WOPI-ProofOld': sign(this.old, data),
    };
  }
}

function sign(key: KeyObject, data: Buffer): string {
  return createSign('RSA-SHA256').update(data).sign(key, 'base64');
}

/** Check a proof the way a WOPI host does (for tests): `X-WOPI-Proof` against the current or old
 * key, or `X-WOPI-ProofOld` against the current key. */
export function verifyProof(
  keys: { modulus: string; exponent: string; oldmodulus: string; oldexponent: string },
  input: { accessToken: string; url: string; timestamp: bigint; proof: string; proofOld: string },
): boolean {
  const data = proofBytes(input.accessToken, input.url, input.timestamp);
  const key = (n: string, e: string) =>
    createPublicKey({ key: { kty: 'RSA', n: Buffer.from(n, 'base64').toString('base64url'), e: Buffer.from(e, 'base64').toString('base64url') }, format: 'jwk' });
  const current = key(keys.modulus, keys.exponent);
  const old = key(keys.oldmodulus, keys.oldexponent);
  const ok = (k: KeyObject, sig: string) => {
    try {
      return createVerify('RSA-SHA256').update(data).verify(k, sig, 'base64');
    } catch {
      return false;
    }
  };
  return ok(current, input.proof) || ok(old, input.proof) || ok(current, input.proofOld);
}
