import { generateKeyPairSync } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { ProofKeys, proofBytes, ticks, verifyProof } from '../../src/proof.js';

const ms = JSON.parse(readFileSync(new URL('../fixtures/ms-proof-key-cases.json', import.meta.url), 'utf8')) as {
  discovery: Record<string, string>;
  cases: Array<{ name: string; accessToken: string; timestamp: string; url: string; proof: string; proofOld: string; valid: boolean }>;
};

const pem = () => generateKeyPairSync('rsa', { modulusLength: 2048 }).privateKey.export({ type: 'pkcs8', format: 'pem' }).toString();

describe('proof verification matches Microsoft’s published cases', () => {
  for (const c of ms.cases) {
    it(`${c.name} is ${c.valid ? 'valid' : 'invalid'}`, () => {
      const keys = { modulus: ms.discovery.modulus!, exponent: ms.discovery.exponent!, oldmodulus: ms.discovery.oldmodulus!, oldexponent: ms.discovery.oldexponent! };
      expect(verifyProof(keys, { accessToken: c.accessToken, url: c.url, timestamp: BigInt(c.timestamp), proof: c.proof, proofOld: c.proofOld })).toBe(c.valid);
    });
  }
});

describe('ProofKeys', () => {
  it('signs a request that its own discovery attributes verify', () => {
    const keys = new ProofKeys(pem());
    const url = 'http://nextcloud.localhost:8080/index.php/apps/richdocuments/wopi/files/42_ocabc?access_token=Tok3n';
    const h = keys.headers(url, 'Tok3n', Date.parse('2026-11-30T10:00:00Z'));
    const attrs = keys.discoveryAttributes();
    expect(verifyProof(attrs as never, { accessToken: 'Tok3n', url, timestamp: BigInt(h['X-WOPI-TimeStamp']!), proof: h['X-WOPI-Proof']!, proofOld: h['X-WOPI-ProofOld']! })).toBe(true);
    // A different URL (or query) is a different proof: Nextcloud signs what it received.
    expect(verifyProof(attrs as never, { accessToken: 'Tok3n', url: url.replace('42_', '43_'), timestamp: BigInt(h['X-WOPI-TimeStamp']!), proof: h['X-WOPI-Proof']!, proofOld: h['X-WOPI-ProofOld']! })).toBe(false);
  });

  it('signs with the old key too during a rotation, and publishes both', () => {
    const current = pem();
    const old = pem();
    const keys = new ProofKeys(current, old);
    const attrs = keys.discoveryAttributes();
    expect(attrs.modulus).not.toBe(attrs.oldmodulus);
    const url = 'https://docs.example/wopi/files/1?access_token=a';
    const h = keys.headers(url, 'a');
    const onlyOld = { modulus: attrs.oldmodulus!, exponent: attrs.oldexponent!, oldmodulus: attrs.oldmodulus!, oldexponent: attrs.oldexponent! };
    // A host that still only knows the old key accepts X-WOPI-ProofOld.
    expect(verifyProof(onlyOld, { accessToken: 'a', url, timestamp: BigInt(h['X-WOPI-TimeStamp']!), proof: h['X-WOPI-ProofOld']!, proofOld: h['X-WOPI-ProofOld']! })).toBe(true);
  });

  it('publishes a CryptoAPI PUBLICKEYBLOB whose modulus is the published one, reversed', () => {
    const attrs = new ProofKeys(pem()).discoveryAttributes();
    const blob = Buffer.from(attrs.value!, 'base64');
    expect([...blob.subarray(0, 8)]).toEqual([0x06, 0x02, 0x00, 0x00, 0x00, 0xa4, 0x00, 0x00]);
    expect(blob.subarray(8, 12).toString('latin1')).toBe('RSA1');
    expect(blob.readUInt32LE(12)).toBe(2048);
    expect(blob.readUInt32LE(16)).toBe(65537);
    expect(Buffer.from(blob.subarray(20)).reverse().toString('base64')).toBe(attrs.modulus);
    // Microsoft's sample key has the same header.
    expect(Buffer.from(ms.discovery.value!, 'base64').subarray(0, 12).toString('hex')).toBe(blob.subarray(0, 12).toString('hex'));
  });

  it('builds the signed bytes as richdocuments does: lengths, upper-cased URL, 8-byte ticks', () => {
    const b = proofBytes('tok', 'http://h/a?x=y', 5n);
    expect(b.readUInt32BE(0)).toBe(3);
    expect(b.subarray(4, 7).toString()).toBe('tok');
    expect(b.readUInt32BE(7)).toBe(14);
    expect(b.subarray(11, 25).toString()).toBe('HTTP://H/A?X=Y');
    expect(b.readUInt32BE(25)).toBe(8);
    expect(b.readBigInt64BE(29)).toBe(5n);
    expect(ticks(0)).toBe(621355968000000000n);
  });
});
